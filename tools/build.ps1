[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$InfoBase,

    [string]$Platform = 'C:\Program Files\1cv8\8.3.27.2170\bin\1cv8.exe'
)

$ErrorActionPreference = 'Stop'

$projectRoot = Split-Path -Parent $PSScriptRoot
$source = Join-Path $projectRoot 'src\COMМиграторДанных.xml'
$formSource = Join-Path $projectRoot 'src\COMМиграторДанных\Forms\ОсновнаяФорма\Ext\Form.xml'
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
