[CmdletBinding()]
param(
    [string]$MigratorRoot = (Split-Path -Parent $PSScriptRoot),

    [string]$MigratorVersion = '',

    [string]$ProviderVersion = '',

    [string]$ExternalProcessor = '',

    [string]$ExtensionRoot = '',

    [string]$A1sRoot = '',

    [ValidateSet('no-init','dual-init')][string]$PreparationMode = 'dual-init',

    [switch]$CreateArchive
)

$ErrorActionPreference = 'Stop'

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

$migratorRootPath = [System.IO.Path]::GetFullPath($MigratorRoot)
if ([string]::IsNullOrWhiteSpace($ExtensionRoot)) { $ExtensionRoot = Join-Path $migratorRootPath '..\buh_migration' }
if ([string]::IsNullOrWhiteSpace($A1sRoot)) { $A1sRoot = Join-Path $migratorRootPath '..\A1s_package' }
$extensionRoot = [System.IO.Path]::GetFullPath($ExtensionRoot)
$a1sRoot = [System.IO.Path]::GetFullPath($A1sRoot)
$objectModule = Join-Path $migratorRootPath 'src\COMМиграторДанных\Ext\ObjectModule.bsl'
if (-not (Test-Path -LiteralPath $objectModule -PathType Leaf)) {
    throw "Модуль объекта мигратора не найден: $objectModule"
}

if ([string]::IsNullOrWhiteSpace($MigratorVersion)) {
    $objectModuleText = Get-Content -LiteralPath $objectModule -Raw -Encoding UTF8
    $versions = @(
        [System.Text.RegularExpressions.Regex]::Matches(
            $objectModuleText,
            '(?ms)^Функция ВерсияМигратора\(\) Экспорт\s+УстановитьПривилегированныйРежим\(Истина\);\s+Возврат "(?<version>\d+\.\d+\.\d+)";\s+КонецФункции') |
            ForEach-Object { $_.Groups['version'].Value } |
            Sort-Object -Unique
    )
    if ($versions.Count -ne 1) {
        throw 'Не удалось однозначно определить версию мигратора из функции ВерсияМигратора().'
    }
    $MigratorVersion = $versions[0]
}

if ([string]::IsNullOrWhiteSpace($ExternalProcessor)) {
    $ExternalProcessor = Join-Path $migratorRootPath 'build\research-deferred-initialization\COMМиграторДанных.epf'
}
$externalProcessorPath = [System.IO.Path]::GetFullPath($ExternalProcessor)
if (-not (Test-Path -LiteralPath $externalProcessorPath -PathType Leaf)) {
    throw "Собранная обработка для поставки не найдена: $externalProcessorPath"
}

if ($ProviderVersion -notmatch '^\d+\.\d+\.\d+\.\d+$') {
    throw 'Укажите полную версию БП поставщика: -ProviderVersion 3.0.210.11.'
}

$deliveryRoot = Join-Path $migratorRootPath 'delivery-local'
# Ветки и коммиты записываются в README; имя комплекта содержит префикс COMMigratorData, версию и дату.
$gitRoot = $migratorRootPath.Replace('\', '/')
$branchOutput = & git -c "safe.directory=$gitRoot" -C $migratorRootPath branch --show-current
if ($LASTEXITCODE -ne 0) { throw 'Не удалось определить ветку Git для README поставки.' }
$branchName = ([string]$branchOutput).Trim()
if ([string]::IsNullOrWhiteSpace($branchName)) { throw 'Сборка поставки требует именованную ветку Git.' }
$extensionGitRoot = $extensionRoot.Replace('\', '/')
$extensionBranch = ([string](& git -c "safe.directory=$extensionGitRoot" -C $extensionRoot branch --show-current)).Trim()
if ($LASTEXITCODE -ne 0 -or [string]::IsNullOrWhiteSpace($extensionBranch)) { throw 'Не удалось определить ветку расширения.' }
$migratorCommit = ([string](& git -c "safe.directory=$gitRoot" -C $migratorRootPath rev-parse HEAD)).Trim()
if ($LASTEXITCODE -ne 0) { throw 'Не удалось определить коммит мигратора.' }
$extensionCommit = ([string](& git -c "safe.directory=$extensionGitRoot" -C $extensionRoot rev-parse HEAD)).Trim()
if ($LASTEXITCODE -ne 0) { throw 'Не удалось определить коммит расширения.' }
$a1sGitRoot = $a1sRoot.Replace('\', '/')
$a1sBranch = ([string](& git -c "safe.directory=$a1sGitRoot" -C $a1sRoot branch --show-current)).Trim()
if ($LASTEXITCODE -ne 0 -or [string]::IsNullOrWhiteSpace($a1sBranch)) { throw 'Не удалось определить ветку A1s.' }
$a1sCommit = ([string](& git -c "safe.directory=$a1sGitRoot" -C $a1sRoot rev-parse HEAD)).Trim()
if ($LASTEXITCODE -ne 0) { throw 'Не удалось определить коммит A1s.' }

$packageName = "COMMigratorData-$MigratorVersion-BP-$ProviderVersion-$((Get-Date).ToString('yyyyMMdd'))"
$packagePath = Join-Path $deliveryRoot $packageName
$stagingName = '.staging-' + [System.Guid]::NewGuid().ToString('N')
$stagingPath = Join-Path $deliveryRoot $stagingName
$extensionArtifacts = @(
    'IT_УвеличениеКодаПланаСчетов.cfe',
    'IT_ОсновноеРасширение.cfe',
    'A1s.cfe'
)
# Поставка содержит основные документы, исполняемые артефакты и средство обновления баз.
# Отчёты проверок, исторические аудиты и проектные материалы остаются в репозиториях.
$preparationGuide = if ($PreparationMode -eq 'dual-init') { 'DUAL-INITIALIZATION-GUIDE.md' } else { 'DEFERRED-INITIALIZATION-PLAN-20260922.md' }
$releaseDocument = "RELEASE-$MigratorVersion-$($PreparationMode.ToUpperInvariant()).md"
$migratorDocuments = @(
    $preparationGuide,
    'USER-GUIDE.md',
    'OPEN-MIGRATION-ISSUES.md',
    'WRITE-EQUIVALENCE-RULES.md',
    'docs/INITIALIZED-TARGET-MAPPING-KEYS-20261020.md',
    'docs/INITIALIZED-TARGET-DECISIONS-20261022.md',
    $releaseDocument
)
$extensionDocuments = @(
    'BORROWED-REGISTER-STORAGE-LIMITATIONS.md',
    'PROPERTY-TAX-SHADOW-20260918.md',
    'DATA-STORAGE-COVERAGE.md'
)
$deliveryTools = @('tools/Update-1CBases.ps1')
New-Item -ItemType Directory -Path $deliveryRoot -Force | Out-Null
New-Item -ItemType Directory -Path $stagingPath -Force | Out-Null
try {
    $artifactRoot = Join-Path $stagingPath 'artifacts'
    New-Item -ItemType Directory -Path $artifactRoot -Force | Out-Null
    Copy-Item -LiteralPath $externalProcessorPath -Destination $artifactRoot -Force
    foreach ($artifactName in $extensionArtifacts) {
        $artifactSource = Join-Path $extensionRoot "build\$artifactName"
        if ($artifactName -eq 'IT_ОсновноеРасширение.cfe') {
            $artifactSource = Join-Path $extensionRoot "build\research-deferred-initialization\$artifactName"
        } elseif ($artifactName -eq 'A1s.cfe') {
            $artifactSource = Join-Path $a1sRoot "build\$artifactName"
        }
        if (-not (Test-Path -LiteralPath $artifactSource -PathType Leaf)) {
            throw "Артефакт расширения для поставки не найден: $artifactSource"
        }
        Copy-Item -LiteralPath $artifactSource -Destination $artifactRoot -Force
    }

    $docsRoot = Join-Path $stagingPath 'docs'
    New-Item -ItemType Directory -Path $docsRoot -Force | Out-Null
    foreach ($documentName in $migratorDocuments) {
        $documentSource = Join-Path $migratorRootPath $documentName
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
    $toolsRoot = Join-Path $stagingPath 'tools'
    New-Item -ItemType Directory -Path $toolsRoot -Force | Out-Null
    foreach ($toolName in $deliveryTools) {
        $toolSource = Join-Path $extensionRoot $toolName
        if (-not (Test-Path -LiteralPath $toolSource -PathType Leaf)) {
            throw "Инструмент для поставки не найден: $toolSource"
        }
        Copy-Item -LiteralPath $toolSource -Destination $toolsRoot -Force
    }

    # Перенаправляем ссылки на файлы, реально входящие в переносимый комплект.
    foreach ($documentFile in Get-ChildItem -LiteralPath $docsRoot -File) {
        $documentText = Get-Content -LiteralPath $documentFile.FullName -Raw -Encoding UTF8
        $documentText = $documentText.Replace('(build/COMМиграторДанных.epf)', '(../artifacts/COMМиграторДанных.epf)')
        foreach ($artifactName in $extensionArtifacts) {
            $documentText = $documentText.Replace("(../buh_migration/build/$artifactName)", "(../artifacts/$artifactName)")
            $documentText = $documentText.Replace("(../buh_migration/build/research-deferred-initialization/$artifactName)", "(../artifacts/$artifactName)")
            $documentText = $documentText.Replace("(../A1s_package/build/$artifactName)", "(../artifacts/$artifactName)")
        }
        $documentText = $documentText.Replace('(docs/INITIALIZED-TARGET-MAPPING-KEYS-20261020.md)', '(INITIALIZED-TARGET-MAPPING-KEYS-20261020.md)')
        $documentText = $documentText.Replace('(docs/INITIALIZED-TARGET-DECISIONS-20261022.md)', '(INITIALIZED-TARGET-DECISIONS-20261022.md)')
        foreach ($documentName in $extensionDocuments) {
            $documentText = $documentText.Replace("(../buh_migration/docs/$documentName)", "($documentName)")
        }
        Set-Content -LiteralPath $documentFile.FullName -Value $documentText -Encoding UTF8 -NoNewline
    }

    $packageReadme = @"
# COMМиграторДанных $MigratorVersion — комплект $PreparationMode

Дата упаковки: **$((Get-Date).ToString('yyyy-MM-dd'))**.
Версия БП поставщика: **$ProviderVersion**.

Исходники мигратора: $branchName, коммит $migratorCommit.
Исходники расширения: $extensionBranch, коммит $extensionCommit.
Исходники A1s: $a1sBranch, коммит $a1sCommit.

- [Подготовка чистого приёмника и запуск]($preparationGuide).
- [Руководство оператора](USER-GUIDE.md).
- [Изменения текущей версии]($releaseDocument).
- [Пакетное обновление мигрированных баз](../tools/Update-1CBases.ps1).
- [Открытые вопросы](OPEN-MIGRATION-ISSUES.md).
- [Согласованные правила эквивалентности](WRITE-EQUIVALENCE-RULES.md).
- [Ограничения полей регистров](BORROWED-REGISTER-STORAGE-LIMITATIONS.md).

В ../artifacts/ находятся EPF и три расширения CFE: IT_УвеличениеКодаПланаСчетов,
IT_ОсновноеРасширение и A1s. В чистом приёмнике установите все три до первого
запуска Предприятия. A1s вынесен из основного расширения; эти версии нужны вместе.
Для уже заполненной базы переход со встроенного A1s требует отдельного переноса
данных A1sMC_Macros, A1sDONNodes и A1sDONEdges.

Для пакетного обновления скопируйте нужный CFE в каталог tools рядом со скриптом.
Чтобы обновить A1s, выберите A1s.cfe и укажите внутреннее имя A1s. Скрипт обновляет
только уже установленное расширение; отсутствующее расширение он не создаёт.

До первого запуска Предприятия создайте admin в Конфигураторе с ролями
АдминистраторСистемы, ПолныеПрава, ИнтерактивноеОткрытиеВнешнихОтчетовИОбработок
и отключённой защитой от опасных действий. Используйте главную кнопку «Основная
миграция» и новый checkpoint. Подробности — в документах выше.
"@
    Set-Content -LiteralPath (Join-Path $docsRoot 'README.md') -Value $packageReadme -Encoding UTF8
    $checksumLines = Get-ChildItem -LiteralPath $stagingPath -Recurse -File |
        ForEach-Object {
            $relativePath = [System.IO.Path]::GetRelativePath(
                $stagingPath, $_.FullName).Replace('\', '/')
            $hash = (Get-FileHash -LiteralPath $_.FullName -Algorithm SHA256).Hash.ToLowerInvariant()
            [pscustomobject]@{ RelativePath = $relativePath; Line = "$hash *$relativePath" }
        } |
        Sort-Object RelativePath |
        Select-Object -ExpandProperty Line

    $artifactCount = (Get-ChildItem -LiteralPath $artifactRoot -File).Count
    $packageFileCount = (Get-ChildItem -LiteralPath $stagingPath -Recurse -File).Count
    if ($artifactCount -ne 4) {
        throw "В комплекте должно быть четыре артефакта, получено: $artifactCount"
    }
    if ($packageFileCount -ne (4 + $migratorDocuments.Count + $extensionDocuments.Count + $deliveryTools.Count + 1)) {
        throw "Комплект поставки неожиданно разросся: файлов=$packageFileCount"
    }

    Remove-GeneratedDeliveryDirectory -DeliveryRoot $deliveryRoot -TargetPath $packagePath
    Move-Item -LiteralPath $stagingPath -Destination $packagePath
} catch {
    if (Test-Path -LiteralPath $stagingPath) {
        Remove-GeneratedDeliveryDirectory -DeliveryRoot $deliveryRoot -TargetPath $stagingPath
    }
    throw
}

$checksumErrors = 0
$checksumLines |
    ForEach-Object {
        if ($_ -notmatch '^([0-9a-f]{64}) \*(.+)$') {
            $checksumErrors++
            return
        }
        $expectedHash = $Matches[1]
        $filePath = Join-Path $packagePath $Matches[2]
        if (-not (Test-Path -LiteralPath $filePath -PathType Leaf)) {
            $checksumErrors++
            return
        }
        $actualHash = (Get-FileHash -LiteralPath $filePath -Algorithm SHA256).Hash.ToLowerInvariant()
        if ($actualHash -ne $expectedHash) {
            $checksumErrors++
        }
    }
if ($checksumErrors -ne 0) {
    throw "Проверка SHA-256 локальной поставки завершилась ошибками: $checksumErrors"
}

Write-Output $packagePath

if ($CreateArchive) {
    $archivePath = Join-Path $deliveryRoot "$packageName.zip"
    $archiveSources = @(
        (Join-Path $packagePath 'artifacts'),
        (Join-Path $packagePath 'docs'),
        (Join-Path $packagePath 'tools')
    )
    Compress-Archive -LiteralPath $archiveSources -DestinationPath $archivePath -Force
    Write-Output $archivePath
}
