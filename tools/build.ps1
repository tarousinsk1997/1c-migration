[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$InfoBase,

    [string]$Platform = 'C:\Program Files\1cv8\8.3.27.2170\bin\1cv8.exe',

    [switch]$FullPreflight
)

$ErrorActionPreference = 'Stop'

$projectRoot = Split-Path -Parent $PSScriptRoot
$source = Join-Path $projectRoot 'src\COMМиграторДанных.xml'
$formSource = Join-Path $projectRoot 'src\COMМиграторДанных\Forms\ОсновнаяФорма\Ext\Form.xml'
$formModule = Join-Path $projectRoot 'src\COMМиграторДанных\Forms\ОсновнаяФорма\Ext\Form\Module.bsl'
$buildDirectory = Join-Path $projectRoot 'build'
$output = Join-Path $buildDirectory 'COMМиграторДанных.epf'
$log = Join-Path $buildDirectory 'designer-build.log'

if (-not (Test-Path -LiteralPath $Platform -PathType Leaf)) {
    throw "Платформа 1С не найдена: $Platform"
}

if (-not (Test-Path -LiteralPath $source -PathType Leaf)) {
    throw "Корневой XML обработки не найден: $source"
}

if (-not (Test-Path -LiteralPath $formSource -PathType Leaf)) {
    throw "XML основной формы обработки не найден: $formSource"
}

if (-not (Test-Path -LiteralPath $formModule -PathType Leaf)) {
    throw "Модуль основной формы обработки не найден: $formModule"
}

$formDocument = [xml](Get-Content -LiteralPath $formSource -Raw -Encoding UTF8)
$objectAttribute = $formDocument.SelectSingleNode(
    "/*[local-name()='Form']/*[local-name()='Attributes']/*[local-name()='Attribute' and @name='Объект']")
$objectType = if ($null -ne $objectAttribute) {
    $objectAttribute.SelectSingleNode("*[local-name()='Type']/*[local-name()='Type']")
} else {
    $null
}
$mainAttribute = if ($null -ne $objectAttribute) {
    $objectAttribute.SelectSingleNode("*[local-name()='MainAttribute']")
} else {
    $null
}
if ($null -eq $objectType -or
    $objectType.InnerText -ne 'cfg:ExternalDataProcessorObject.COMМиграторДанных' -or
    $null -eq $mainAttribute -or $mainAttribute.InnerText -ne 'true') {
    throw 'Основная форма должна содержать основной реквизит Объект типа ExternalDataProcessorObject.COMМиграторДанных.'
}

$requiredDumpAttributes = @(
    'КаталогКастомногоДампа',
    'КаталогТиповогоДампа',
    'ИгнорироватьФормыПриСканированииДампов'
)
foreach ($requiredAttribute in $requiredDumpAttributes) {
    $attributeNode = $formDocument.SelectSingleNode(
        "/*[local-name()='Form']/*[local-name()='Attributes']/*[local-name()='Attribute' and @name='$requiredAttribute']")
    if ($null -eq $attributeNode) {
        throw "На основной форме отсутствует реквизит сканирования дампа: $requiredAttribute"
    }
}

$dumpScanCommand = $formDocument.SelectSingleNode(
    "/*[local-name()='Form']/*[local-name()='Commands']/*[local-name()='Command' and @name='СканироватьДамп']")
$dumpScanAction = if ($null -ne $dumpScanCommand) {
    $dumpScanCommand.SelectSingleNode("*[local-name()='Action']")
} else {
    $null
}
if ($null -eq $dumpScanAction -or $dumpScanAction.InnerText -ne 'СканироватьДамп') {
    throw 'На основной форме отсутствует отдельная команда СканироватьДамп.'
}

$dumpSourcesCommand = $formDocument.SelectSingleNode(
    "/*[local-name()='Form']/*[local-name()='Commands']/*[local-name()='Command' and @name='СканироватьДампСИсходниками']")
$dumpSourcesAction = if ($null -ne $dumpSourcesCommand) {
    $dumpSourcesCommand.SelectSingleNode("*[local-name()='Action']")
} else {
    $null
}
if ($null -eq $dumpSourcesAction -or
    $dumpSourcesAction.InnerText -ne 'СканироватьДампСИсходниками') {
    throw 'На основной форме отсутствует команда дельты с исходниками.'
}

$lightDryRunCommand = $formDocument.SelectSingleNode(
    "/*[local-name()='Form']/*[local-name()='Commands']/*[local-name()='Command' and @name='ОблегченнаяПроверкаЗначений']")
$lightDryRunAction = if ($null -ne $lightDryRunCommand) {
    $lightDryRunCommand.SelectSingleNode("*[local-name()='Action']")
} else {
    $null
}

$extensionsCheckCommand = $formDocument.SelectSingleNode(
    "/*[local-name()='Form']/*[local-name()='Commands']/*[local-name()='Command' and @name='ПроверитьРасширения']")
$extensionsCheckAction = if ($null -ne $extensionsCheckCommand) {
    $extensionsCheckCommand.SelectSingleNode("*[local-name()='Action']")
} else {
    $null
}
if ($null -eq $extensionsCheckAction -or
    $extensionsCheckAction.InnerText -ne 'ПроверитьРасширения') {
    throw 'На основной форме отсутствует отдельная команда проверки работоспособности расширений.'
}
$restorePredefinedCommand = $formDocument.SelectSingleNode(
    "/*[local-name()='Form']/*[local-name()='Commands']/*[local-name()='Command' and @name='ВосстановитьПредопределенныеДанные']")
$restorePredefinedAction = if ($null -ne $restorePredefinedCommand) {
    $restorePredefinedCommand.SelectSingleNode("*[local-name()='Action']")
} else {
    $null
}
if ($null -eq $restorePredefinedAction -or
    $restorePredefinedAction.InnerText -ne 'ВосстановитьПредопределенныеДанные') {
    throw 'На основной форме отсутствует отдельная команда восстановления предопределённых данных.'
}
if ($null -eq $lightDryRunAction -or
    $lightDryRunAction.InnerText -ne 'ОблегченнаяПроверкаЗначений') {
    throw 'На основной форме отсутствует отдельная команда облегченного dry-run.'
}

$formModuleText = Get-Content -LiteralPath $formModule -Raw -Encoding UTF8
$allModuleText = (Get-ChildItem -LiteralPath (Join-Path $projectRoot 'src') -Recurse -File -Filter '*.bsl' |
    ForEach-Object { Get-Content -LiteralPath $_.FullName -Raw -Encoding UTF8 }) -join "`n"
$directNewPropertyPattern = 'Новый\s+[\p{L}\p{N}_]+\([^()\r\n;]*\)\s*\.'
$invalidDirectNewCalls = Get-ChildItem -LiteralPath (Join-Path $projectRoot 'src') -Recurse -File -Filter '*.bsl' |
    ForEach-Object {
        $lineNumber = 0
        Get-Content -LiteralPath $_.FullName -Encoding UTF8 | ForEach-Object {
            $lineNumber++
            if ($_ -match $directNewPropertyPattern) {
                "{0}:{1}: {2}" -f $_.FullName, $lineNumber, $_.Trim()
            }
        }
    }
if ($invalidDirectNewCalls) {
    throw "Нельзя сразу обращаться к свойствам объектов, объявленных через Новый:`n$($invalidDirectNewCalls -join "`n")"
}
$localProcedureNames = [regex]::Matches(
    $formModuleText,
    '(?im)^\s*(?:Асинх\s+)?Процедура\s+([\p{L}\p{N}_]+)\s*\(') |
    ForEach-Object { $_.Groups[1].Value } |
    Sort-Object -Unique
$awaitedLocalProcedures = foreach ($procedureName in $localProcedureNames) {
    if ($formModuleText -match ('(?im)\bЖдать\s+' + [regex]::Escape($procedureName) + '\s*\(')) {
        $procedureName
    }
}
if ($awaitedLocalProcedures) {
    throw "Оператор Ждать обращается к процедуре как к функции: $($awaitedLocalProcedures -join ', ')"
}
$unsupportedThinClientCalls = [regex]::Matches(
    $formModuleText,
    '(?im)\bЗагРег\s*\(')
if ($unsupportedThinClientCalls.Count -gt 0) {
    throw 'Модуль формы содержит недоступный в тонком клиенте вызов ЗагРег().'
}
if ($formModuleText -match '(?im)^\s*Заголовок\s*=\s*Новый\s+') {
    throw 'Локальная переменная Заголовок конфликтует со стандартным свойством управляемой формы.'
}
$requiredDumpModuleMarkers = @(
    'Асинх Процедура СканироватьДамп',
    'Асинх Процедура СканироватьДампСИсходниками',
    'Асинх Процедура ВыгрузитьФормыИМакеты',
    'СформироватьЖурналДельтыДамповНаКлиенте',
    'УровеньСжатияZIP.Максимальный',
    'all-differences-paths-only',
    'all-differences-with-sources',
    'typical/<path>; custom/<path>',
    '#Если ТолстыйКлиентУправляемоеПриложение Или ТолстыйКлиентОбычноеПриложение Тогда',
    'thin-client-binary-to-server',
    'containsSourceCode',
    'requiresSourceExtraction',
    'scannerVersion", "1.5.0-own-object-forms',
    'formsExcluded',
    'ownObjectFormsIncluded',
    'ownObjectFullDefinitionIncluded',
    'formsAndTemplatesOnly',
    'helpExcluded',
    'serviceDumpArtifactsExcluded',
    'nonFormLogicIncluded',
    'ФайлДампаРазрешенФильтромФормКлиент',
    'not-stored-paths-only',
    'ПолучитьСписокФайловНаКлиенте',
    'durationsSeconds',
    'ХешированиеДанных(ХешФункция.SHA256)',
    'ОблегченнаяПроверкаЗначений',
    'ВыполнитьДиагностикуСистемныхДанных',
    'ХранилищеВариантовОтчетов',
    'DynamicListsUserSettingsStorage',
    'dry-run-light',
    'IT_ДКПС_ДиагностикаРасширения.ПроверитьРаботоспособность()',
    'Документы.ПоступлениеТоваровУслуг.ПустаяСсылка()',
    'ПланыСчетов.Хозрасчетный.ДневнаяРеализацияФизЛицо',
    'Метаданные.ПланыВидовХарактеристик.ВидыСубконтоХозрасчетные.Тип',
    'СравнитьМинимальнуюЕмкость',
    'МиграторПредопределенные',
    'УникальныеМетаданныеИнициализированы',
    'ВосстановитьПредопределенныеДанныеБСП',
    'СтандартныеПодсистемыСервер.ВосстановитьПредопределенныеЭлементы()',
    'УстановитьОбновлениеПредопределенныхДанныхИнформационнойБазы',
    'ОбновлениеПредопределенныхДанных.ОбновлятьАвтоматически',
    'ПодготовитьОбъектыПредопределенныхДанных',
    'ПолучитьСостояниеПредопределенныхДанных',
    'КоличествоЧастичноЗаполненныхОбъектов',
    'Менеджер.УстановитьОбновлениеПредопределенныхДанных(',
    'Менеджер.УстановитьИнициализациюПредопределенныхДанных(Ложь)',
    'ИнициализироватьПредопределенныеДанные()',
    'Метаданные.ПланыВидовХарактеристик',
    'Метаданные.ПланыСчетов',
    'Метаданные.ПланыВидовРасчета',
    'УстановитьПривилегированныйРежим(Истина)',
    'УстановитьПривилегированныйРежим(Ложь)',
    'Для проверки запустите отдельную диагностику'
)
foreach ($requiredMarker in $requiredDumpModuleMarkers) {
    if (-not $allModuleText.Contains($requiredMarker)) {
        throw "Модуль формы не содержит обязательную часть сканера дампа: $requiredMarker"
    }
}

$forbiddenSystemDataMarkers = @(
    'ИменаИсточника=',
    'ИменаПриемника=',
    'Выборка.User',
    'Выборка.Пользователь',
    'Выборка.ObjectKey',
    'Выборка.SettingsKey',
    'ОписаниеПользователя.Name',
    'ОписаниеПользователя.UUID',
    'Пользователи[Индекс].Имя',
    'ПримерыИсточника=',
    'ПримерыПриемника='
)
foreach ($forbiddenMarker in $forbiddenSystemDataMarkers) {
    if ($allModuleText.Contains($forbiddenMarker)) {
        throw "SystemData содержит запрещенное журналирование идентификаторов: $forbiddenMarker"
    }
}
if (-not $allModuleText.Contains('<redacted-raw-user-data>') -or
    -not $allModuleText.Contains('<redacted-user-key>') -or
    -not $allModuleText.Contains('<redacted-field-value>') -or
    -not $allModuleText.Contains('ЭтоСобытиеЧувствительныхДанныхПользователя') -or
    -not $allModuleText.Contains('ЭтоФазаДанныхБезЗначенийВЖурнале')) {
    throw 'Отсутствует обязательное обезличивание событий Справочник.Пользователи.'
}

New-Item -ItemType Directory -Path $buildDirectory -Force | Out-Null
Remove-Item -LiteralPath $output -Force -ErrorAction SilentlyContinue
Remove-Item -LiteralPath $log -Force -ErrorAction SilentlyContinue

$arguments = @(
    'DESIGNER'
    "/F$InfoBase"
    '/DisableStartupMessages'
    '/DisableStartupDialogs'
    '/LoadExternalDataProcessorOrReportFromFiles'
    $source
    $output
    "/Out$log"
)

$process = Start-Process -FilePath $Platform -ArgumentList $arguments -Wait -PassThru -WindowStyle Hidden
$details = if (Test-Path -LiteralPath $log) { Get-Content -LiteralPath $log -Raw } else { '' }
$logHasErrors = $details -match '(?im)Ошибка загрузки|Неверное свойство|Неизвестная версия|Ожидается символ'
if ($process.ExitCode -ne 0 -or -not (Test-Path -LiteralPath $output -PathType Leaf) -or $logHasErrors) {
    throw "Designer не собрал обработку (код $($process.ExitCode)).`n$details"
}

Write-Output $output

$smokeParameters = @{
    InfoBase = $InfoBase
    ExternalProcessor = $output
}
if ($FullPreflight) {
    $smokeParameters.FullPreflight = $true
}
& (Join-Path $PSScriptRoot 'smoke-test.ps1') @smokeParameters
