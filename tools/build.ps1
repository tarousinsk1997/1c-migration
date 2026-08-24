[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$InfoBase,

    [string]$Platform = 'C:\Program Files\1cv8\8.3.27.2170\bin\1cv8.exe'
)

$ErrorActionPreference = 'Stop'

$projectRoot = Split-Path -Parent $PSScriptRoot
$source = Join-Path $projectRoot 'src\COMМиграторДанных.xml'
$buildDirectory = Join-Path $projectRoot 'build'
$output = Join-Path $buildDirectory 'COMМиграторДанных.epf'
$log = Join-Path $buildDirectory 'designer-build.log'

if (-not (Test-Path -LiteralPath $Platform -PathType Leaf)) {
    throw "Платформа 1С не найдена: $Platform"
}

if (-not (Test-Path -LiteralPath $source -PathType Leaf)) {
    throw "Корневой XML обработки не найден: $source"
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

& (Join-Path $PSScriptRoot 'smoke-test.ps1') -InfoBase $InfoBase -ExternalProcessor $output -FullPreflight
