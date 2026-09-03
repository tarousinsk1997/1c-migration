[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$InfoBase,

    [string]$Platform = 'C:\Program Files\1cv8\8.3.27.2170\bin\1cv8.exe',

    [switch]$FullPreflight,

    [switch]$SkipLocalDelivery,

    [switch]$OnlyLocalDelivery
)

$ErrorActionPreference = 'Stop'

$projectRoot = Split-Path -Parent $PSScriptRoot
$source = Join-Path $projectRoot 'src\COMМиграторДанных.xml'
$formSource = Join-Path $projectRoot 'src\COMМиграторДанных\Forms\ОсновнаяФорма\Ext\Form.xml'
$formModule = Join-Path $projectRoot 'src\COMМиграторДанных\Forms\ОсновнаяФорма\Ext\Form\Module.bsl'
$objectModule = Join-Path $projectRoot 'src\COMМиграторДанных\Ext\ObjectModule.bsl'
$equivalenceRules = Join-Path $projectRoot 'WRITE-EQUIVALENCE-RULES.md'
$buildDirectory = Join-Path $projectRoot 'build'
$output = Join-Path $buildDirectory 'COMМиграторДанных.epf'
$log = Join-Path $buildDirectory 'designer-build.log'

if ($SkipLocalDelivery -and $OnlyLocalDelivery) {
    throw 'Параметры SkipLocalDelivery и OnlyLocalDelivery нельзя использовать одновременно.'
}

function Remove-GeneratedDeliveryDirectory {
    param(
        [Parameter(Mandatory = $true)]
        [string]$DeliveryRoot,

        [Parameter(Mandatory = $true)]
        [string]$TargetPath
    )

    $rootPath = [System.IO.Path]::GetFullPath($DeliveryRoot).TrimEnd('\') + '\'
    $resolvedTarget = [System.IO.Path]::GetFullPath($TargetPath).TrimEnd('\')
    if (-not $resolvedTarget.StartsWith(
            $rootPath,
            [System.StringComparison]::OrdinalIgnoreCase) -or
        (Split-Path -Parent $resolvedTarget) -ne $rootPath.TrimEnd('\')) {
        throw "Отказ от удаления каталога вне корня локальной поставки: $resolvedTarget"
    }
    if (Test-Path -LiteralPath $resolvedTarget) {
        Remove-Item -LiteralPath $resolvedTarget -Recurse -Force
    }
}

function Publish-LocalDelivery {
    param(
        [Parameter(Mandatory = $true)]
        [string]$MigratorRoot,

        [Parameter(Mandatory = $true)]
        [string]$MigratorVersion,

        [Parameter(Mandatory = $true)]
        [string]$ExternalProcessor
    )

    $extensionRoot = [System.IO.Path]::GetFullPath(
        (Join-Path $MigratorRoot '..\buh_migration'))
    $deliveryRoot = Join-Path $MigratorRoot 'delivery-local'
    $packageName = "COMMigratorData-$MigratorVersion-$((Get-Date).ToString('yyyyMMdd'))"
    $packagePath = Join-Path $deliveryRoot $packageName
    $stagingName = '.staging-' + [System.Guid]::NewGuid().ToString('N')
    $stagingPath = Join-Path $deliveryRoot $stagingName
    $extensionArtifacts = @(
        'IT_УвеличениеКодаПланаСчетов.cfe',
        'IT_ОсновноеРасширение.cfe'
    )
    $migratorDocuments = @(
        'README.md',
        'USER-GUIDE.md',
        'OPEN-MIGRATION-ISSUES.md',
        'MIGRATION-CHANNEL-COVERAGE.md',
        'DIAGNOSTIC-PHASE-DESIGN.md',
        'WRITE-PHASE-DESIGN.md',
        'WRITE-EQUIVALENCE-RULES.md',
        'WRITE-RESUME-JOURNAL-DESIGN.md'
    )
    $extensionDocuments = @(
        'BORROWED-REGISTER-STORAGE-LIMITATIONS.md',
        'DATA-STORAGE-COVERAGE.md'
    )

    New-Item -ItemType Directory -Path $deliveryRoot -Force | Out-Null
    New-Item -ItemType Directory -Path $stagingPath -Force | Out-Null
    try {
        $artifactRoot = Join-Path $stagingPath 'artifacts'
        New-Item -ItemType Directory -Path $artifactRoot -Force | Out-Null
        Copy-Item -LiteralPath $ExternalProcessor -Destination $artifactRoot -Force
        foreach ($artifactName in $extensionArtifacts) {
            $artifactSource = Join-Path $extensionRoot "build\$artifactName"
            if (-not (Test-Path -LiteralPath $artifactSource -PathType Leaf)) {
                throw "Артефакт расширения для поставки не найден: $artifactSource"
            }
            Copy-Item -LiteralPath $artifactSource -Destination $artifactRoot -Force
        }

        $docsRoot = Join-Path $stagingPath 'docs'
        New-Item -ItemType Directory -Path $docsRoot -Force | Out-Null
        foreach ($documentName in $migratorDocuments) {
            $documentSource = Join-Path $MigratorRoot $documentName
            if (-not (Test-Path -LiteralPath $documentSource -PathType Leaf)) {
                throw "Документ мигратора для поставки не найден: $documentSource"
            }
            Copy-Item -LiteralPath $documentSource -Destination $docsRoot -Force
        }
        foreach ($documentName in $extensionDocuments) {
            $documentSource = Join-Path $extensionRoot "docs\$documentName"
            if (-not (Test-Path -LiteralPath $documentSource -PathType Leaf)) {
                throw "Документ расширения для поставки не найден: $documentSource"
            }
            Copy-Item -LiteralPath $documentSource -Destination $docsRoot -Force
        }

        $packageReadme = @"
# Локальный комплект поставки COMМиграторДанных $MigratorVersion

Дата сборки комплекта: **$((Get-Date).ToString('yyyy-MM-dd'))**.

Начальная точка: [руководство пользователя](docs/USER-GUIDE.md).

Каталог artifacts/ содержит ровно три исполняемых артефакта: обработку EPF и два расширения CFE. Каталог docs/ содержит только документацию первичной поставки. Исходники расширений, XML-дампы, скрипты и журнальные аудиты в комплект не копируются.

Целостность файлов проверяется по SHA256SUMS.txt. Каталог delivery-local/ должен оставаться исключенным из Git.
"@
        Set-Content -LiteralPath (Join-Path $stagingPath 'README.md') -Value $packageReadme -Encoding UTF8

        $checksumPath = Join-Path $stagingPath 'SHA256SUMS.txt'
        $checksumLines = Get-ChildItem -LiteralPath $stagingPath -Recurse -File |
            Where-Object { $_.FullName -ne $checksumPath } |
            ForEach-Object {
                $relativePath = [System.IO.Path]::GetRelativePath(
                    $stagingPath, $_.FullName).Replace('\', '/')
                $hash = (Get-FileHash -LiteralPath $_.FullName -Algorithm SHA256).Hash.ToLowerInvariant()
                [pscustomobject]@{ RelativePath = $relativePath; Line = "$hash *$relativePath" }
            } |
            Sort-Object RelativePath |
            Select-Object -ExpandProperty Line
        Set-Content -LiteralPath $checksumPath -Value $checksumLines -Encoding UTF8

        Remove-GeneratedDeliveryDirectory -DeliveryRoot $deliveryRoot -TargetPath $packagePath
        Move-Item -LiteralPath $stagingPath -Destination $packagePath
    } catch {
        if (Test-Path -LiteralPath $stagingPath) {
            Remove-GeneratedDeliveryDirectory -DeliveryRoot $deliveryRoot -TargetPath $stagingPath
        }
        throw
    }

    Write-Output $packagePath
}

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

if (-not (Test-Path -LiteralPath $equivalenceRules -PathType Leaf)) {
    throw "Канонический реестр эквивалентности записи не найден: $equivalenceRules"
}

$equivalenceText = Get-Content -LiteralPath $equivalenceRules -Raw -Encoding UTF8
$requiredEquivalenceChannels = @(
    'PredefinedRestoration',
    'ReferenceShells',
    'ObjectData',
    'Константы',
    'Регистры, перерасчеты и итоги',
    'Последовательности',
    'Регистрации изменений планов обмена',
    'Нумерация',
    'Системные хранилища настроек',
    'Регламентные задания',
    'История данных',
    'Платформенные пользователи ИБ'
)
foreach ($requiredChannel in $requiredEquivalenceChannels) {
    if (-not $equivalenceText.Contains($requiredChannel)) {
        throw "В WRITE-EQUIVALENCE-RULES.md не описан канал: $requiredChannel"
    }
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
    'ТолькоФормыОбъектовОУ'
)
foreach ($requiredAttribute in $requiredDumpAttributes) {
    $attributeNode = $formDocument.SelectSingleNode(
        "/*[local-name()='Form']/*[local-name()='Attributes']/*[local-name()='Attribute' and @name='$requiredAttribute']")
    if ($null -eq $attributeNode) {
        throw "На основной форме отсутствует реквизит сканирования дампа: $requiredAttribute"
    }
}
$obsoleteDumpFlag = $formDocument.SelectSingleNode(
    "/*[local-name()='Form']/*[local-name()='Attributes']/*[local-name()='Attribute' and @name='ИгнорироватьФормыПриСканированииДампов']")
if ($null -ne $obsoleteDumpFlag) {
    throw 'Устаревший общий флаг UI конфликтует с четырьмя явными режимами сканирования.'
}

$requiredWriteResumeAttributes = @(
    'РазмерБатчаРегистров',
    'ПродолжатьЗапись',
    'ПутьЖурналаПродолжения',
    'ИспользоватьПолныйXDTO',
    'ЗаписыватьВРегистрыПриНесоответствииСтруктуры'
)
foreach ($requiredAttribute in $requiredWriteResumeAttributes) {
    $attributeNode = $formDocument.SelectSingleNode(
        "/*[local-name()='Form']/*[local-name()='Attributes']/*[local-name()='Attribute' and @name='$requiredAttribute']")
    if ($null -eq $attributeNode) {
        throw "На основной форме отсутствует реквизит продолжения записи: $requiredAttribute"
    }
}
$batchSizeField = $formDocument.SelectSingleNode(
    "/*[local-name()='Form']//*[local-name()='InputField' and @name='РазмерБатчаРегистров']")
if ($null -eq $batchSizeField) {
    throw 'На основной форме отсутствует поле ввода размера батча независимых регистров.'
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

$requiredDumpCommands = @{
    'СканироватьДамп' = 'СканироватьДамп'
    'СканироватьДампСИсходниками' = 'СканироватьДампСИсходниками'
    'ВыгрузитьЛогикуИДанные' = 'ВыгрузитьЛогикуИДанные'
    'ВыгрузитьФормыИМакеты' = 'ВыгрузитьФормыИМакеты'
}
foreach ($dumpCommandName in $requiredDumpCommands.Keys) {
    $dumpCommand = $formDocument.SelectSingleNode(
        "/*[local-name()='Form']/*[local-name()='Commands']/*[local-name()='Command' and @name='$dumpCommandName']")
    $dumpAction = if ($null -ne $dumpCommand) {
        $dumpCommand.SelectSingleNode("*[local-name()='Action']")
    } else {
        $null
    }
    if ($null -eq $dumpAction -or
        $dumpAction.InnerText -ne $requiredDumpCommands[$dumpCommandName]) {
        throw "Команда клиентского сканирования $dumpCommandName не подключена к форме."
    }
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
$referenceShellsCommand = $formDocument.SelectSingleNode(
    "/*[local-name()='Form']/*[local-name()='Commands']/*[local-name()='Command' and @name='СозданиеСсылочныхОбъектов']")
$referenceShellsAction = if ($null -ne $referenceShellsCommand) {
    $referenceShellsCommand.SelectSingleNode("*[local-name()='Action']")
} else {
    $null
}
if ($null -eq $referenceShellsAction -or
    $referenceShellsAction.InnerText -ne 'СозданиеСсылочныхОбъектов') {
    throw 'Первая записывающая фаза не подключена к форме.'
}
$requiredWriteCommands = @{
    'ЗаполнениеОбъектов' = 'ЗаполнениеОбъектов'
    'ПереносКонстант' = 'ПереносКонстант'
    'ПереносРегистров' = 'ПереносРегистров'
    'ИнвентаризацияЗаписейРегистров' = 'ИнвентаризацияЗаписейРегистров'
	'ПереносПерерасчетов' = 'ПереносПерерасчетов'
    'ПересчетИтоговРегистров' = 'ПересчетИтоговРегистров'
    'ПереносПоследовательностей' = 'ПереносПоследовательностей'
    'ПереносРегистрацийИзменений' = 'ПереносРегистрацийИзменений'
    'ВалидацияСостоянияНумерации' = 'ВалидацияСостоянияНумерации'
    'ПереносСистемныхХранилищ' = 'ПереносСистемныхХранилищ'
    'ПереносАдминистративныхДанных' = 'ПереносАдминистративныхДанных'
    'ПереносПользователейИБ' = 'ПереносПользователейИБ'
	'ИтоговаяВалидация' = 'ИтоговаяВалидация'
    'ПродоваяМиграция' = 'ПродоваяМиграция'
    'ВыбратьЖурналПродолжения' = 'ВыбратьЖурналПродолжения'
    'ПродолжитьПолныйТестЗаписи' = 'ПродолжитьПолныйТестЗаписи'
}
foreach ($writeCommandName in $requiredWriteCommands.Keys) {
    $writeCommand = $formDocument.SelectSingleNode(
        "/*[local-name()='Form']/*[local-name()='Commands']/*[local-name()='Command' and @name='$writeCommandName']")
    $writeAction = if ($null -ne $writeCommand) {
        $writeCommand.SelectSingleNode("*[local-name()='Action']")
    } else {
        $null
    }
    if ($null -eq $writeAction -or
        $writeAction.InnerText -ne $requiredWriteCommands[$writeCommandName]) {
        throw "Записывающая команда $writeCommandName не подключена к собственной процедуре формы."
    }
}
$fullTestCommand = $formDocument.SelectSingleNode(
    "/*[local-name()='Form']/*[local-name()='Commands']/*[local-name()='Command' and @name='ПолныйТест']")
$fullTestAction = if ($null -ne $fullTestCommand) {
    $fullTestCommand.SelectSingleNode("*[local-name()='Action']")
} else {
    $null
}
if ($null -eq $fullTestAction -or $fullTestAction.InnerText -ne 'ПолныйТест') {
    throw 'На основной форме отсутствует команда «Полный тест».'
}
$requiredDiagnosticCommands = @(
    'СостояниеРегистров',
    'РегистрацияИзменений',
    'Нумерация',
    'АдминистративныеКаналы'
)
foreach ($requiredDiagnosticCommand in $requiredDiagnosticCommands) {
    $diagnosticCommand = $formDocument.SelectSingleNode(
        "/*[local-name()='Form']/*[local-name()='Commands']/*[local-name()='Command' and @name='$requiredDiagnosticCommand']")
    $diagnosticAction = if ($null -ne $diagnosticCommand) {
        $diagnosticCommand.SelectSingleNode("*[local-name()='Action']")
    } else {
        $null
    }
    if ($null -eq $diagnosticAction -or
        $diagnosticAction.InnerText -ne $requiredDiagnosticCommand) {
        throw "На основной форме отсутствует отдельная диагностическая команда $requiredDiagnosticCommand."
    }
}
if ($null -eq $lightDryRunAction -or
    $lightDryRunAction.InnerText -ne 'ОблегченнаяПроверкаЗначений') {
    throw 'На основной форме отсутствует отдельная команда облегченного dry-run.'
}

$formModuleText = Get-Content -LiteralPath $formModule -Raw -Encoding UTF8
$objectModuleText = Get-Content -LiteralPath $objectModule -Raw -Encoding UTF8
$migratorVersions = @(
    [System.Text.RegularExpressions.Regex]::Matches(
        $objectModuleText,
        'migratorVersion"\s*,\s*"(?<version>\d+\.\d+\.\d+)"') |
        ForEach-Object { $_.Groups['version'].Value } |
        Sort-Object -Unique
)
if ($migratorVersions.Count -ne 1) {
    throw 'Не удалось однозначно определить версию мигратора из заголовков журналов.'
}
$migratorVersion = $migratorVersions[0]
if ($OnlyLocalDelivery) {
    if (-not (Test-Path -LiteralPath $output -PathType Leaf)) {
        throw "Собранная обработка для локальной поставки не найдена: $output"
    }
    $deliveryPath = Publish-LocalDelivery `
        -MigratorRoot $projectRoot `
        -MigratorVersion $migratorVersion `
        -ExternalProcessor $output
    Write-Output "Локальный комплект поставки: $deliveryPath"
    return
}
if ($formModuleText -notmatch 'РазмерБатчаРегистров\s*=\s*5000\s*;' -or
    $formModuleText -notmatch 'ПутьЖурналаПродолжения,\s*РазмерБатчаРегистров\)' -or
    $objectModuleText -notmatch 'independentRegisterBatchSize' -or
    $objectModuleText -notmatch 'configuredBatchSize') {
    throw 'Размер батча независимых регистров не проходит от формы в фазу и checkpoint-журнал.'
}
if ($formModuleText -notmatch 'ИспользоватьПолныйXDTO\s*=\s*Истина\s*;') {
    throw 'XDTO-first должен быть включен по умолчанию при открытии формы.'
}

# Привилегированный режим действует только в пределах серверного вызова.
# Поэтому каждый серверный вход формы и каждый экспортный вход объектного
# модуля обязан включать его первой исполняемой строкой. Явный сброс внутри
# обработки запрещен: он может выключить режим у внешнего вызывающего кода.
$formModuleLines = @(Get-Content -LiteralPath $formModule -Encoding UTF8)
for ($lineIndex = 0; $lineIndex -lt $formModuleLines.Count; $lineIndex++) {
    if ($formModuleLines[$lineIndex] -notmatch '^\s*&НаСервере(?:БезКонтекста)?\s*$') {
        continue
    }
    $declarationIndex = $lineIndex + 1
    while ($declarationIndex -lt $formModuleLines.Count -and
        $formModuleLines[$declarationIndex] -notmatch '^\s*(?:Функция|Процедура)\s+') {
        $declarationIndex++
    }
    $signatureEndIndex = $declarationIndex
    while ($signatureEndIndex -lt $formModuleLines.Count -and
        $formModuleLines[$signatureEndIndex] -notmatch '\)\s*$') {
        $signatureEndIndex++
    }
    $firstStatementIndex = $signatureEndIndex + 1
    while ($firstStatementIndex -lt $formModuleLines.Count -and
        [string]::IsNullOrWhiteSpace($formModuleLines[$firstStatementIndex])) {
        $firstStatementIndex++
    }
    if ($firstStatementIndex -ge $formModuleLines.Count -or
        $formModuleLines[$firstStatementIndex].Trim() -ne 'УстановитьПривилегированныйРежим(Истина);') {
        throw "Серверный вход формы в строке $($lineIndex + 1) не включает привилегированный режим первой командой."
    }
}

$objectModuleLines = @(Get-Content -LiteralPath $objectModule -Encoding UTF8)
for ($lineIndex = 0; $lineIndex -lt $objectModuleLines.Count; $lineIndex++) {
    if ($objectModuleLines[$lineIndex] -notmatch 'Экспорт\s*$') {
        continue
    }
    $firstStatementIndex = $lineIndex + 1
    while ($firstStatementIndex -lt $objectModuleLines.Count -and
        [string]::IsNullOrWhiteSpace($objectModuleLines[$firstStatementIndex])) {
        $firstStatementIndex++
    }
    if ($firstStatementIndex -ge $objectModuleLines.Count -or
        $objectModuleLines[$firstStatementIndex].Trim() -ne 'УстановитьПривилегированныйРежим(Истина);') {
        throw "Экспортный серверный вход объектного модуля в строке $($lineIndex + 1) не включает привилегированный режим первой командой."
    }
}
if ($formModuleText.Contains('УстановитьПривилегированныйРежим(Ложь)') -or
    $objectModuleText.Contains('УстановитьПривилегированныйРежим(Ложь)') -or
    $objectModuleText.Contains('SetPrivilegedMode(Ложь)')) {
    throw 'В обработке запрещен преждевременный сброс привилегированного режима.'
}
if ($formModuleText -notmatch 'ПолныйТестНаСервере\(КаталогПолногоТеста\)' -or
    $formModuleText -notmatch 'СформироватьСтрокуСоединенияИсточника\(\),\s*КаталогПолногоТеста' -or
    $formModuleText -notmatch 'Не Результат\.ЕстьОшибки,\s*Истина\)') {
    throw 'Полный тест формы не включает потоковые фазовые журналы и компактный итог без дублей.'
}
$diagnosticRows = @(
    $formDocument.SelectSingleNode(
        "/*[local-name()='Form']//*[local-name()='UsualGroup' and @name='ДиагностикиСтрока1']"),
    $formDocument.SelectSingleNode(
        "/*[local-name()='Form']//*[local-name()='UsualGroup' and @name='ДиагностикиСтрока2']")
)
if ($diagnosticRows -contains $null) {
    throw 'Диагностические кнопки не разложены по строкам.'
}
foreach ($diagnosticRow in $diagnosticRows) {
    $buttonsInRow = @($diagnosticRow.SelectNodes(
        "./*[local-name()='ChildItems']/*[local-name()='Button']"))
    if ($buttonsInRow.Count -gt 7) {
        throw "В строке диагностик $($diagnosticRow.name) больше семи кнопок."
    }
}
$writeRows = @(
    $formDocument.SelectSingleNode(
        "/*[local-name()='Form']//*[local-name()='UsualGroup' and @name='ФазыМиграцииСтрока1']"),
    $formDocument.SelectSingleNode(
        "/*[local-name()='Form']//*[local-name()='UsualGroup' and @name='ФазыМиграцииСтрока2']"),
    $formDocument.SelectSingleNode(
        "/*[local-name()='Form']//*[local-name()='UsualGroup' and @name='ФазыМиграцииСтрока3']")
)
if ($writeRows -contains $null) {
    throw 'Кнопки записывающих фаз не разложены по строкам.'
}
foreach ($writeRow in $writeRows) {
    $buttonsInRow = @($writeRow.SelectNodes(
        "./*[local-name()='ChildItems']/*[local-name()='Button']"))
    if ($buttonsInRow.Count -gt 7) {
        throw "В строке записывающих фаз $($writeRow.name) больше семи кнопок."
    }
}
$lastWriteRowButtons = @($writeRows[2].SelectNodes(
    "./*[local-name()='ChildItems']/*[local-name()='Button']"))
$lastWriteRowButtonNames = @($lastWriteRowButtons | ForEach-Object { $_.name })
$finalValidationButtonIndex = [array]::IndexOf($lastWriteRowButtonNames, 'ИтоговаяВалидация')
$platformUsersButtonIndex = [array]::IndexOf($lastWriteRowButtonNames, 'ПереносПользователейИБ')
if ($finalValidationButtonIndex -lt 0 -or $platformUsersButtonIndex -lt 0 -or
    $finalValidationButtonIndex -gt $platformUsersButtonIndex) {
    throw 'На форме PlatformUsers должна находиться после FinalValidation в последней строке записывающих фаз.'
}
$allModuleText = (Get-ChildItem -LiteralPath (Join-Path $projectRoot 'src') -Recurse -File -Filter '*.bsl' |
    ForEach-Object { Get-Content -LiteralPath $_.FullName -Raw -Encoding UTF8 }) -join "`n"
$requiredWriteFixMarkers = @(
    'СовпадаетЗанятыйМаксимум',
    'ОжидаемоеСубконто.Количество() = 0',
    'phaseOrderVersion", 4',
    'Результат.Добавить("PredefinedRestoration")',
    'ВыполнитьВосстановлениеПредопределенныхДанныхДляПолногоТеста',
    '22-platform-users'
)
foreach ($requiredMarker in $requiredWriteFixMarkers) {
    if (-not $objectModuleText.Contains($requiredMarker)) {
        throw "Объектный модуль не содержит обязательную коррекцию записывающей фазы: $requiredMarker"
    }
}
$finalValidationOrderMarker = 'Результат.Добавить("FinalValidation")'
$platformUsersOrderMarker = 'Результат.Добавить("PlatformUsers")'
$finalValidationOrderIndex = $objectModuleText.IndexOf($finalValidationOrderMarker)
$platformUsersOrderIndex = $objectModuleText.IndexOf($platformUsersOrderMarker)
if ($finalValidationOrderIndex -lt 0 -or $platformUsersOrderIndex -lt 0 -or
    $finalValidationOrderIndex -gt $platformUsersOrderIndex -or
    $objectModuleText.Contains('PlatformUsers.ФазовыйReadBack')) {
    throw 'PlatformUsers должна оставаться последней фазой после FinalValidation без фиктивного предварительного read-back.'
}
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
if ($formModuleText.Contains('РассчитатьSHA256ДвоичныхДанныхНаСервере')) {
    throw 'Клиентский сканер дампов не должен отправлять локальные файлы на сервер ради SHA-256.'
}
$requiredDumpModuleMarkers = @(
    'Асинх Процедура СканироватьДамп',
    'Асинх Процедура СканироватьДампСИсходниками',
    'Асинх Процедура ВыгрузитьЛогикуИДанные',
    'Асинх Процедура ВыгрузитьФормыИМакеты',
    'СформироватьЖурналДельтыДамповНаКлиенте',
    'УровеньСжатияZIP.Максимальный',
    'paths-only',
    'all-sources',
    'logic-and-data',
    'forms-and-templates',
    'typical/<path>; custom/<path>',
    '#Если ТолстыйКлиентУправляемоеПриложение Или ТолстыйКлиентОбычноеПриложение Тогда',
    'thin-client-omitted-no-server-calls',
    'containsSourceCode',
    'requiresSourceExtraction',
    'scannerVersion", "1.9.0-all-ui-packages',
    'formsExcluded',
    'templatesExcluded',
    'ownObjectFormsIncluded',
    'ownObjectFullDefinitionIncluded',
    'formsAndTemplatesOnly',
    'allMetadataFormTemplateSelectionApplied',
    'helpExcluded',
    'serviceDumpArtifactsExcluded',
    'nonFormLogicIncluded',
    'ФайлДампаРазрешенФильтромФормКлиент',
    'ОтобратьФормыВсехОбъектовНаКлиенте',
    'ОтобратьМакетыВсехОбъектовНаКлиенте',
    'ПакетыUIРазличаютсяНаКлиенте',
    'ПакетыФормыРазличаютсяНаКлиенте',
    'НайтиОбъектыСРеквизитамиОУНаКлиенте',
    'ПолучитьОтобранныеПутиФормИМакетовНаКлиенте',
    'ИмяФормыЗаканчиваетсяЦифройНаКлиенте',
    'ouObjectAttributeFilterEnabled',
    'originalCustomObjectsAlwaysIncluded',
    'ouAttributes',
    'changed-vendor-form',
    'removed-vendor-form',
    'Рар_КодСправочникаОУ',
    'Рар_КодДокументаОУ',
    'Рар_Изменено',
    'formBinExcluded',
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
    'ПолучитьКаноническоеИмяПредопределенныхДанныхИсточника',
    'Источник.GetPredefinedValueFullName(СсылкаИсточника)',
    '.ДвиженияССубконто',
    'СубконтоРегистраБухгалтерии',
    'ЕстьОшибкиФазы',
    'независимые read-only фазы будут продолжены',
    'ИсточникДиагностическогоПрогона = ПодключитьсяКИсточнику(',
    'ПолучитьИлиОткрытьИсточник',
    'ОткрытьИсточникДляДиагностики',
    'ИсточникДиагностическойФазы',
    'Процедура ПолныйТест',
    'Процедура СостояниеРегистров',
    'Процедура РегистрацияИзменений',
    'Процедура Нумерация',
    'XMLRoundtripПроверено',
    'ПолныйXDTOКругПроверено',
    'УстановитьИспользованиеПолногоXDTO',
    'ИспользованиеПолногоXDTOРазрешено',
    'СериализоватьЗначениеИсточникаXDTO',
    'ВыполнитьСамопроверкуОписанияТиповБезПолногоXDTO',
    'ВыполнитьСамопроверкуПолногоXDTO',
    'ВыполнитьСамопроверкуПереназначенияСсылокXDTOObjectData',
    'ПопытатьсяЗаписатьObjectDataЧерезXDTO',
    'ПодготовитьКартуПереназначенияСсылокXDTO',
    'XDTOОтключенныеТипы',
    'XDTOCOMСериализацийИсточника',
    'ДвоичныхДанныхSHA256Проверено',
    'ВычислитьSHA256ДвоичныхДанных',
    'Выборка.Settings',
    'COM-соединение с источником открыто один раз',
    '"Inventory"',
    'СоздатьТаблицуПакетовЗаписи',
    'СоздатьКонтекстЗаписывающихФаз',
    'СоздатьТаблицуСостоянияРегистров',
    'ВыполнитьДиагностикуСостоянияРегистров',
    'GetTotalsUsing()',
    'ПолучитьИспользованиеИтогов()',
    'GetMinTotalsPeriod()',
    'ПолучитьМинимальныйПериодРассчитанныхИтогов()',
    'ПолучитьМаксимальныйПериодРассчитанныхИтогов()',
    '"RegisterState"',
    'СоздатьТаблицуРегистрацииИзменений',
    'ВыполнитьДиагностикуРегистрацииИзменений',
    'Источник.ExchangePlans.SelectChanges(',
    'ВыборкаИзменений.Get()',
    'УдалениеОбъекта',
    'МиграторУзлы.НомерПринятого',
    'ПолучитьСостояниеУзлаПланаОбменаПриемника',
    '"ExchangeChanges"',
    'СоздатьТаблицуСостоянияНумерации',
    'ВыполнитьДиагностикуНумерации',
    'внутренний следующий номер не запрашивался',
    '"Numbering"',
    'СоздатьТаблицуАдминистративныхКаналов',
    'ВыполнитьДиагностикуАдминистративныхКаналов',
    'Источник.ScheduledJobs.GetScheduledJobs()',
    'Источник.DataHistory.SelectVersions(',
    'НедоступноВнешнемуСоединению',
    '"AdministrativeState"',
    'SelectDefaultSettings()',
    'ВыбратьНастройкиПоУмолчанию()',
    'GetAggregates()',
    'ПолучитьАгрегаты()',
    'НумераторИсточника.NumberLength',
    'ПроверитьВложенноеЗначениеХранилища',
    'ВыполнитьСамопроверкуВложенногоХранилищаЗначения',
    'ЗначениеВСтрокуВнутр(Значение)',
    'КонтрольнаяСуммаИсточник',
    'ЗаписьРазрешена',
    'ВосстановитьЧастичноЗаполненныеПредопределенныеДанные',
    'ОбновлениеИнформационнойБазы.УдалитьДанные',
    'КонфликтующийОбъект.Удалить()',
    'КодИспользования = СокрЛП(Строка(ОбъектМетаданных.Использование))',
    'ПредварительныйАнализЗаписи',
    'ПроверитьПолнотуПредопределенныхДанных',
    'Менеджер.УстановитьОбновлениеПредопределенныхДанных(',
    'Менеджер.УстановитьИнициализациюПредопределенныхДанных(Ложь)',
    'ИнициализироватьПредопределенныеДанные()',
    'Метаданные.ПланыВидовХарактеристик',
    'Метаданные.ПланыСчетов',
    'Метаданные.ПланыВидовРасчета',
    'УстановитьПривилегированныйРежим(Истина)',
    'СоединениеИсточника.SetPrivilegedMode(Истина)',
    'Для контроля сопоставления с источником запустите отдельную диагностику'
	'ВыполнитьИтоговуюВалидациюЗаписи'
	'FinalValidationCoverage'
	'ПланСчетов.СемантическийПорядок'
	'ПланВидовРасчета.ВедущиеВидыРасчета'
	'Задача.РеквизитыАдресации'
	'IntegrationQueues'
	'DataSeparation'
	'Регистр целиком пропущен: структурное сопоставление неполно, частичная запись запрещена.'
	'ИзНихСтруктурныхБлокеров='
	'"blocked_structure"'
	'УстановитьЗаписьРегистровПриНесоответствииСтруктуры'
	'ЗаписьРегистровПриНесоответствииСтруктурыРазрешена'
	'RegisterKeyCollisions'
	'register-key-collisions'
	'ЗаписыватьВРегистрыПриНесоответствииСтруктуры = Истина'
	'ВыполнитьСамопроверкуПроекцииРегистров'
	'ВидСубконто = Неопределено Или Не ЗначениеЗаполнено(ВидСубконто)'
	'ЗаписатьИлиАгрегироватьИсключениеРегистра'
	'ЗаписатьИтогиАгрегированныхОшибокРегистров'
	'МетаданныеИсточника.Dimensions.Count()'
	'Если Не НовоеЗадание И ПустаяСтрока(НесовпавшиеПоля) Тогда'
	'ТекущаяВерсияПолнотекстовогоПоискаИсточника'
	'СостояниеКартыXDTO.ОшибкиПодготовки'
	'ИсключеноПолитикой; СервисыИнтеграцииОтсутствуют'
)
foreach ($requiredMarker in $requiredDumpModuleMarkers) {
    if (-not $allModuleText.Contains($requiredMarker)) {
        throw "Модуль формы не содержит обязательную часть сканера дампа: $requiredMarker"
    }
}
if ($objectModuleText.Contains('Сервис.Channels') -or
    $objectModuleText.Contains('Сервис.Каналы') -or
    $objectModuleText.Contains('IntegrationServices[Сервис.Name]')) {
    throw 'Осознанно исключенный канал сервисов интеграции снова обращается к COM/API очередей.'
}

$forbiddenSystemDataMarkers = @(
    'ИменаИсточника=',
    'ИменаПриемника=',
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
    -not $allModuleText.Contains('ЭтоФазаПользователейПлатформы') -or
    -not $allModuleText.Contains('ЭтоФазаДанныхБезЗначенийВЖурнале')) {
    throw 'Отсутствует обязательное обезличивание прикладных или платформенных пользователей.'
}
$requiredSensitiveCatalogs = @(
    'Справочник.Организации'
    'Справочник.ФизическиеЛица'
    'Справочник.Сотрудники'
    'Справочник.БанковскиеСчета'
)
foreach ($requiredSensitiveCatalog in $requiredSensitiveCatalogs) {
    if (-not $allModuleText.Contains($requiredSensitiveCatalog)) {
        throw "Отсутствует обязательное обезличивание чувствительного справочника: $requiredSensitiveCatalog"
    }
}

New-Item -ItemType Directory -Path $buildDirectory -Force | Out-Null
$candidateOutput = [System.IO.Path]::Combine(
    $buildDirectory,
    [System.IO.Path]::GetFileNameWithoutExtension($output) + '.candidate.epf')
Remove-Item -LiteralPath $candidateOutput -Force -ErrorAction SilentlyContinue
Remove-Item -LiteralPath $log -Force -ErrorAction SilentlyContinue

$arguments = @(
    'DESIGNER'
    "/F$InfoBase"
    '/DisableStartupMessages'
    '/DisableStartupDialogs'
    '/LoadExternalDataProcessorOrReportFromFiles'
    $source
    $candidateOutput
    "/Out$log"
)

$process = Start-Process -FilePath $Platform -ArgumentList $arguments -Wait -PassThru -WindowStyle Hidden
$details = if (Test-Path -LiteralPath $log) { Get-Content -LiteralPath $log -Raw } else { '' }
$logHasErrors = $details -match '(?im)Ошибка загрузки|Неверное свойство|Неизвестная версия|Ожидается символ'
if ($process.ExitCode -ne 0 -or -not (Test-Path -LiteralPath $candidateOutput -PathType Leaf) -or $logHasErrors) {
    Remove-Item -LiteralPath $candidateOutput -Force -ErrorAction SilentlyContinue
    throw "Designer не собрал обработку (код $($process.ExitCode)).`n$details"
}

Move-Item -LiteralPath $candidateOutput -Destination $output -Force

Write-Output $output

$smokeParameters = @{
    InfoBase = $InfoBase
    ExternalProcessor = $output
}
if ($FullPreflight) {
    $smokeParameters.FullPreflight = $true
}
& (Join-Path $PSScriptRoot 'smoke-test.ps1') @smokeParameters

if (-not $SkipLocalDelivery) {
    $deliveryPath = Publish-LocalDelivery `
        -MigratorRoot $projectRoot `
        -MigratorVersion $migratorVersion `
        -ExternalProcessor $output
    Write-Output "Локальный комплект поставки: $deliveryPath"
}
