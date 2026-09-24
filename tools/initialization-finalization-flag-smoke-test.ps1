[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)][string]$InfoBase,
    [string]$ExternalProcessor = (Join-Path $PSScriptRoot '..\build\research-deferred-initialization\COMМиграторДанных.epf'),
    [string]$COMConnector = 'V85.COMConnector'
)

# The constant is changed only inside a rolled-back transaction in a dedicated test base.
if ((Split-Path -Leaf ([IO.Path]::GetFullPath($InfoBase))) -notlike '.tmp-*') {
    throw 'An isolated .tmp- infobase is required for the constant test.'
}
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
$result = Invoke-COMMethod $processor 'ВыполнитьСамопроверкуФлагаЗавершения'
$summary = [ordered]@{}
foreach ($field in @('Выполнено', 'ЗаписейИБ')) {
    $summary[$field] = Get-COMProperty $result $field
}
if (-not $summary['Выполнено'] -or $summary['ЗаписейИБ'] -ne 0) {
    throw 'Проверка флага завершения не завершена успешно.'
}
$summary | ConvertTo-Json -Compress
