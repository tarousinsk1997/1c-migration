[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)][string]$InfoBase,
    [string]$ExternalProcessor = (Join-Path $PSScriptRoot '..\build\research-deferred-initialization\COMМиграторДанных.epf'),
    [string]$COMConnector = 'V85.COMConnector'
)

# The BSL self-test creates only in-memory values and synthetic references.
# It neither writes catalog objects nor starts migration phases.
$ErrorActionPreference = 'Stop'
function Invoke-COMMethod($Target, [string]$Name, [object[]]$Arguments = @()) {
    return ,$Target.GetType().InvokeMember($Name, [Reflection.BindingFlags]::InvokeMethod,
        $null, $Target, $Arguments)
}
function Get-COMProperty($Target, [string]$Name) {
    return ,$Target.GetType().InvokeMember($Name, [Reflection.BindingFlags]::GetProperty,
        $null, $Target, $null)
}
$connector = New-Object -ComObject $COMConnector
$connection = $connector.Connect('File="' + $InfoBase.Replace('"', '""') + '";')
$protection = Invoke-COMMethod $connection 'NewObject' @('UnsafeOperationProtectionDescription')
$protection.GetType().InvokeMember('UnsafeOperationWarnings', [Reflection.BindingFlags]::SetProperty,
    $null, $protection, @($false)) | Out-Null
$manager = Get-COMProperty $connection 'ExternalDataProcessors'
$processor = Invoke-COMMethod $manager 'Create' @([IO.Path]::GetFullPath($ExternalProcessor), $false, $protection)
. (Join-Path $PSScriptRoot 'assert-migrator-version.ps1')
Assert-MigratorVersion -Processor $processor
Invoke-COMMethod $processor 'УстановитьОбходСодержимогоХранилищ' @($true) | Out-Null
$result = Invoke-COMMethod $processor 'ВыполнитьСамопроверкуСоставныхЗначений' @($connection)
$summary = [ordered]@{}
foreach ($field in @('Выполнено', 'ВложенныеСсылки', 'COMFallback', 'КоллизияКлючей', 'ЗаписейИБ')) {
    $summary[$field] = Get-COMProperty $result $field
}
$mapDiagnostics = Invoke-COMMethod $processor 'ВыполнитьДиагностикуСоответствийXDTOБезЗаписи' @($connection)
$summary['СоответствияБезСсылок'] = Get-COMProperty $mapDiagnostics 'Успешно'
$summary['ДиагностикаСоответствий'] = Get-COMProperty $mapDiagnostics 'Текст'
$exchangeDiagnostics = Invoke-COMMethod $processor 'ВыполнитьДиагностикуПравилОбменаXDTOДляФормы' @(
    ('File="' + $InfoBase.Replace('"', '""') + '";'), '', '', $COMConnector)
$summary['ПравилаОбменаБезЗаписи'] = Get-COMProperty $exchangeDiagnostics 'Успешно'
$summary['ДиагностикаПравилОбмена'] = Get-COMProperty $exchangeDiagnostics 'Текст'
if (-not $summary['Выполнено'] -or -not $summary['СоответствияБезСсылок'] -or
    -not $summary['ПравилаОбменаБезЗаписи'] -or $summary['ЗаписейИБ'] -ne 0) {
    throw "Проверка составных значений не завершена успешно. $($summary['ДиагностикаСоответствий']) $($summary['ДиагностикаПравилОбмена'])"
}
$summary | ConvertTo-Json -Compress
