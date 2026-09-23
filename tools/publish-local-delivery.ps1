[CmdletBinding()]
param(
    [string]$MigratorRoot = (Split-Path -Parent $PSScriptRoot),

    [string]$MigratorVersion = '',

    [string]$ExternalProcessor = '',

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
$extensionRoot = [System.IO.Path]::GetFullPath(
    (Join-Path $migratorRootPath '..\buh_migration'))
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

$deliveryRoot = Join-Path $migratorRootPath 'delivery-local'
# Исследовательская ветка: имя комплекта и ZIP нельзя спутать со штатной поставкой.
$packageName = "COMMigratorData-$MigratorVersion-$((Get-Date).ToString('yyyyMMdd'))-no-init"
$packagePath = Join-Path $deliveryRoot $packageName
$stagingName = '.staging-' + [System.Guid]::NewGuid().ToString('N')
$stagingPath = Join-Path $deliveryRoot $stagingName
$extensionArtifacts = @(
    'IT_УвеличениеКодаПланаСчетов.cfe',
    'IT_ОсновноеРасширение.cfe'
)
$migratorDocuments = @(
    'DEFERRED-INITIALIZATION-PLAN-20260922.md',
    'README.md',
    'USER-GUIDE.md',
    'OPEN-MIGRATION-ISSUES.md',
    'MIGRATION-CHANNEL-COVERAGE.md',
    'DIAGNOSTIC-PHASE-DESIGN.md',
    'WRITE-PHASE-DESIGN.md',
    'WRITE-EQUIVALENCE-RULES.md',
    'WRITE-RESUME-JOURNAL-DESIGN.md'
    'PREDEFINED-REFERENCE-FIX-20260917.md'
    'COMPOSITE-VALUES-FIX-20260917.md'
    'REFERENCE-PROJECTION-FIX-20260917.md'
    'STRUCTURE-LOGS-20260917.md'
    'CLIENT-LOGS-20260917.md'
    'PERFORMANCE-PLAN-20260918.md'
    'PERFORMANCE-OPTIMIZATIONS-20260918.md'
    'PERFORMANCE-LOG-ANALYSIS-20260918.md'
    'REGISTRAR-BATCHES-20260918.md'
    'REGISTRAR-DIAGNOSTICS-20260918.md'
    'PREDEFINED-NAME-EXCEPTIONS-20260918.md'
    'TYPED-XDTO-MAP-20260918.md'
    'PREDEFINED-CLEANUP-20260917.md'
    'INITIAL-DATA-DIAGNOSTICS-20260921.md'
    'INITIAL-DATA-CATALOGS-AUDIT-20260921.md'
    'INITIAL-DATA-HANDLERS-20260921.md'
    'MIGRATION-FIX-20260921.md'
    'INITIAL-DATA-MAPPING-20260921.md'
    'EXCHANGE-NODES-FIX-20260921.md'
    'SYSTEM-STORAGES-DIAGNOSTICS-20260921.md'
    'REGISTER-COLLISIONS-DIAGNOSTICS-20260921.md'
    'NUMBERING-ANALYSIS-20260921.md'
    'RELEASE-0.10.45.md',
    'RELEASE-0.10.46.md',
    'RELEASE-0.10.47-NO-INIT.md',
    'RELEASE-0.10.48-NO-INIT.md',
    'RELEASE-0.10.49-NO-INIT.md',
    'reports\logs-22092026-0948-nic\EXTENSION-STATE-AND-FINAL-SETTINGS.md'
)
$extensionDocuments = @(
    'NO-INIT-STARTUP-20260923.md',
    'DEFERRED-INITIALIZATION-AUDIT-20260922.md',
    'BORROWED-REGISTER-STORAGE-LIMITATIONS.md',
    'PROPERTY-TAX-SHADOW-20260918.md',
    'DATA-STORAGE-COVERAGE.md',
    'DEFAULT-FORMS-AUDIT-20260921.md',
    'DEFAULT-FORMS-AUDIT-20260921.csv',
    'DEFAULT-FORMS-RUNTIME-20260921.csv'
)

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

    $checksRoot = Join-Path $stagingPath 'checks'
    New-Item -ItemType Directory -Path $checksRoot -Force | Out-Null
    Copy-Item -LiteralPath (Join-Path $migratorRootPath 'reports\deferred-initialization-20260922\pipeline-verification.json') -Destination $checksRoot
    Copy-Item -LiteralPath (Join-Path $extensionRoot 'reports\deferred-initialization-20260922\suppression-verification.json') -Destination $checksRoot
    Copy-Item -LiteralPath (Join-Path $extensionRoot 'reports\deferred-initialization-20260923\startup-verification.json') -Destination $checksRoot
    Copy-Item -LiteralPath (Join-Path $extensionRoot 'reports\deferred-initialization-20260923\report-variant-fix.json') -Destination $checksRoot
    foreach ($check in @('pipeline-after-fixes.json', 'predefined-completion.json', 'platform-users.json', 'register-totals.json', 'BUILD-CHECKS.json')) {
        Copy-Item -LiteralPath (Join-Path $migratorRootPath "reports\deferred-initialization-20260923\$check") -Destination $checksRoot
    }

    # Перенаправляем ссылки на файлы, реально входящие в переносимый комплект.
    foreach ($documentFile in Get-ChildItem -LiteralPath $docsRoot -File) {
        $documentText = Get-Content -LiteralPath $documentFile.FullName -Raw -Encoding UTF8
        $documentText = $documentText.Replace('(build/COMМиграторДанных.epf)', '(../artifacts/COMМиграторДанных.epf)')
        foreach ($artifactName in $extensionArtifacts) {
            $documentText = $documentText.Replace("(../buh_migration/build/$artifactName)", "(../artifacts/$artifactName)")
        }
        foreach ($documentName in $extensionDocuments) {
            $documentText = $documentText.Replace("(../buh_migration/docs/$documentName)", "($documentName)")
        }
        Set-Content -LiteralPath $documentFile.FullName -Value $documentText -Encoding UTF8 -NoNewline
    }

    $packageReadme = @"
# Локальный комплект поставки COMМиграторДанных $MigratorVersion (без инициализации БСП)

Дата сборки комплекта: **$((Get-Date).ToString('yyyy-MM-dd'))**.

Начальная точка: [подготовка и запуск без инициализации](docs/DEFERRED-INITIALIZATION-PLAN-20260922.md).

Текущие изменения: [0.10.49 — очистка старого сценария](docs/RELEASE-0.10.49-NO-INIT.md).
Исправление вариантов отчётов: [0.10.48 no-init](docs/RELEASE-0.10.48-NO-INIT.md).
Предыдущие исправления: [0.10.47 no-init](docs/RELEASE-0.10.47-NO-INIT.md).
Проверка служебного интерактивного запуска: [23 сентября](docs/NO-INIT-STARTUP-20260923.md).

Исследовательский режим: [состояние и порядок подготовки](docs/DEFERRED-INITIALIZATION-PLAN-20260922.md).
Проверка подавления: [отчёт расширения](docs/DEFERRED-INITIALIZATION-AUDIT-20260922.md).
Документация 0.10.46 относится к исходному обычному режиму; готовность нового пайплайна указана в плане исследования.
Последняя диагностика и политика расширений: [подробности](docs/EXTENSION-STATE-AND-FINAL-SETTINGS.md).

Начиная с 0.10.37: [пакетное чтение и запись регистраторных регистров](docs/REGISTRAR-BATCHES-20260918.md), по умолчанию до 5000 строк или 100 регистраторов без разделения полного набора.

Каталог artifacts/ содержит обработку EPF и два расширения CFE. A1s встроен в основное расширение; отдельного A1s.cfe в этом комплекте нет. Каталог docs/ содержит документацию. Исходники, XML-дампы, скрипты и исходные журналы в комплект не копируются.

Комплект содержит IT_УвеличениеКодаПланаСчетов.cfe и исследовательское IT_ОсновноеРасширение.cfe со встроенным A1s. Отдельное расширение A1s вместе с ним устанавливать не следует. Подготовка пустого приёмника и отключение безопасного режима и защиты от опасных действий до первого сеанса описаны в плане исследования. Точные ветки и коммиты записаны в BUILD-INFO.json.

Журналирование определяется режимом текущей ИБ: файловая пишет сразу, клиент-серверная возвращает пакет на клиент. При подавленной инициализации ХранилищеЗначения переносится как есть, без раскрытия и замены вложенных ссылок. Ручной fallback пользовательских настроек включён по умолчанию; обычный перенос настроек от этого флага не зависит.

В этом режиме не запускайте обычную PredefinedRestoration: она несовместима с подавленной инициализацией. Требуется новый checkpoint; продолжение журналов обычного режима запрещено.

Расширение включает теневой регистр ставок налога и канал его переноса. Изменения прикладного поведения при удалении обращений к другим недоступным полям перечислены в [описании теневого регистра](docs/PROPERTY-TAX-SHADOW-20260918.md). Перед переносом используйте новый checkpoint с текущими признаками политики теневого регистра и режима хранилищ.

Сборка и локальные функциональные проверки выполнены на платформе 8.5.1.1343. Результаты находятся в checks/. Общая статическая проверка расширения содержит 1251 диагностику старых неизменённых модулей; в изменённых модулях инициализации диагностик нет. Полный прогон на рабочих данных, интерактивный запуск после успешного завершения и клиент-серверный вариант не проверены. Это комплект для исследовательского прогона.

Целостность файлов проверяется по SHA256SUMS.txt. Каталог delivery-local/ должен оставаться исключенным из Git.
"@
    Set-Content -LiteralPath (Join-Path $stagingPath 'README.md') `
        -Value $packageReadme -Encoding UTF8

    $buildInfo = [ordered]@{
        migratorVersion = $MigratorVersion
        packageVariant = 'no-init'
        builtAt = (Get-Date).ToString('o')
        migratorCommit = (& git -C $migratorRootPath rev-parse HEAD).Trim()
        migratorBranch = (& git -C $migratorRootPath branch --show-current).Trim()
        migratorDirty = [bool](@(& git -C $migratorRootPath status --porcelain).Count)
        extensionCommit = (& git -C $extensionRoot rev-parse HEAD).Trim()
        extensionBranch = (& git -C $extensionRoot branch --show-current).Trim()
        extensionDirty = [bool](@(& git -C $extensionRoot status --porcelain).Count)
        embeddedA1s = $true
        standaloneA1s = $false
        platform = '8.5.1.1343'
    }
    $buildInfo | ConvertTo-Json | Set-Content -LiteralPath (Join-Path $stagingPath 'BUILD-INFO.json') -Encoding UTF8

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

    $artifactCount = (Get-ChildItem -LiteralPath $artifactRoot -File).Count
    $packageFileCount = (Get-ChildItem -LiteralPath $stagingPath -Recurse -File).Count
    if ($artifactCount -ne 3) {
        throw "В комплекте должно быть три артефакта, получено: $artifactCount"
    }
    if ($packageFileCount -gt 65) {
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
Get-Content -LiteralPath (Join-Path $packagePath 'SHA256SUMS.txt') -Encoding UTF8 |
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
    Compress-Archive -LiteralPath $packagePath -DestinationPath $archivePath -Force
    Write-Output $archivePath
}
