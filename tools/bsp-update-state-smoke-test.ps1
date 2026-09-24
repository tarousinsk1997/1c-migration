[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)][string]$InfoBase,
    [string]$ExternalProcessor = (Join-Path $PSScriptRoot '..\build\research-deferred-initialization\COMМиграторДанных.epf'),
    [string]$COMConnector = 'V85.COMConnector'
)

# Only the isolated build DB: fixture writes and deletes are rolled back by BSL.
$ErrorActionPreference = 'Stop'
if ([IO.Path]::GetFullPath($InfoBase).TrimEnd('\') -ne 'C:\1c-dbs\.tmp-migrator-build-20260902-verified') {
    throw 'This test requires the isolated migrator build database.'
}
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
$result = Invoke-COMMethod $processor 'ВыполнитьСамопроверкуСостоянияБСП' @($connection)
if (-not (Get-COMProperty $result 'Выполнено') -or
    -not (Get-COMProperty $result 'Откат') -or
    (Get-COMProperty $result 'ЗаписейЗафиксировано') -ne 0) {
    throw 'BSP update-state policy self-test failed.'
}
Write-Output ('BSP policy: OK; protected types: ' + (Get-COMProperty $result 'Типов') + '; COM/native snapshots, queue and job reads, drift detection, update trigger, rollback, phantom reference guard, privacy: OK; committed writes: 0.')