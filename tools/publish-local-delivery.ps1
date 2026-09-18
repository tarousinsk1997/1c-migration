[CmdletBinding()]
param(
    [string]$MigratorRoot = (Split-Path -Parent $PSScriptRoot),

    [string]$MigratorVersion = '',

    [string]$ExternalProcessor = ''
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
            'migratorVersion"\s*,\s*"(?<version>\d+\.\d+\.\d+)"') |
            ForEach-Object { $_.Groups['version'].Value } |
            Sort-Object -Unique
    )
    if ($versions.Count -ne 1) {
        throw 'Не удалось однозначно определить версию мигратора из заголовков журналов.'
    }
    $MigratorVersion = $versions[0]
}

if ([string]::IsNullOrWhiteSpace($ExternalProcessor)) {
    $ExternalProcessor = Join-Path $migratorRootPath 'build\COMМиграторДанных.epf'
}
$externalProcessorPath = [System.IO.Path]::GetFullPath($ExternalProcessor)
if (-not (Test-Path -LiteralPath $externalProcessorPath -PathType Leaf)) {
    throw "Собранная обработка для поставки не найдена: $externalProcessorPath"
}

$deliveryRoot = Join-Path $migratorRootPath 'delivery-local'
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
    'PREDEFINED-REFERENCE-FIX-20260917.md'
    'COMPOSITE-VALUES-FIX-20260917.md'
    'REFERENCE-PROJECTION-FIX-20260917.md'
    'STRUCTURE-LOGS-20260917.md'
    'CLIENT-LOGS-20260917.md'
    'REGISTRAR-DIAGNOSTICS-20260918.md'
    'PREDEFINED-NAME-EXCEPTIONS-20260918.md'
    'TYPED-XDTO-MAP-20260918.md'
    'PREDEFINED-CLEANUP-20260917.md'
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
    Copy-Item -LiteralPath $externalProcessorPath -Destination $artifactRoot -Force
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

    $packageReadme = @"
# Локальный комплект поставки COMМиграторДанных $MigratorVersion

Дата сборки комплекта: **$((Get-Date).ToString('yyyy-MM-dd'))**.

Начальная точка: [руководство пользователя](docs/USER-GUIDE.md).

Каталог artifacts/ содержит ровно три исполняемых артефакта: обработку EPF и два расширения CFE. Каталог docs/ содержит только документацию первичной поставки. Исходники расширений, XML-дампы, скрипты и журнальные аудиты в комплект не копируются.

Целостность файлов проверяется по SHA256SUMS.txt. Каталог delivery-local/ должен оставаться исключенным из Git.
"@
    Set-Content -LiteralPath (Join-Path $stagingPath 'README.md') `
        -Value $packageReadme -Encoding UTF8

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
    if ($packageFileCount -gt 30) {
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
