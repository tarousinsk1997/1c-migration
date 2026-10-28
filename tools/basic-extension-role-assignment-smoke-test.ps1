[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)][string]$InfoBase,
    [string]$ExternalProcessor = (Join-Path $PSScriptRoot '..\build\research-deferred-initialization\COMМиграторДанных.epf'),
    [string]$COMConnector = 'V85.COMConnector'
)

# Guarded temporary-base regression for basic role permissions and assignments.
# Synthetic profiles/users are rolled back; extension activation settings may persist.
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
$result = Invoke-COMMethod $processor 'ВыполнитьСамопроверкуНазначенияБазовойРоли' @($connection)
$summary = [ordered]@{}
foreach ($field in @('Выполнено', 'Пользователей', 'ЗаписейТестовыхДанных')) {
    $summary[$field] = Get-COMProperty $result $field
}
if (-not $summary['Выполнено'] -or $summary['ЗаписейТестовыхДанных'] -ne 0) {
    throw 'Проверка базовой роли расширения не завершена успешно.'
}
$summary | ConvertTo-Json -Compress
