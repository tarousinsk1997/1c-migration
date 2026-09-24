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
$result = Invoke-COMMethod $processor 'ВыполнитьСамопроверкуИсключенийПредопределенных' @($connection)
$summary = [ordered]@{}
foreach ($field in @('Выполнено', 'Правил', 'ПроверокГраниц', 'ПроверокОтказа', 'ОбычнаяКопияСохранена', 'ФлагCOMПроверен', 'ЗаписейИБ')) {
    $summary[$field] = Get-COMProperty $result $field
}
if (-not $summary['Выполнено'] -or $summary['ЗаписейИБ'] -ne 0) {
    throw 'Проверка исключений предопределенных не завершена успешно.'
}
$summary | ConvertTo-Json -Compress
