[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)][string]$InfoBase,
    [string]$ExternalProcessor = (Join-Path $PSScriptRoot '..\build\research-deferred-initialization\COMМиграторДанных.epf'),
    [string]$COMConnector = 'V85.COMConnector'
)

# Scratch-only: writes and commits register fixtures with fresh recorder UUIDs, then deletes them.
# Never run this against a user infobase.
$ErrorActionPreference = 'Stop'
function Invoke-COMMethod($Target, [string]$Name, [object[]]$Arguments = @()) {
    return ,$Target.GetType().InvokeMember($Name, [Reflection.BindingFlags]::InvokeMethod,
        $null, $Target, $Arguments)
}
function Get-COMProperty($Target, [string]$Name) {
    return ,$Target.GetType().InvokeMember($Name, [Reflection.BindingFlags]::GetProperty,
        $null, $Target, $null)
}
if ([IO.Path]::GetFullPath($InfoBase).TrimEnd('\') -ne 'C:\1c-dbs\.tmp-migrator-build-20260902-verified') { throw 'Only the isolated build infobase is allowed' }
$connector = New-Object -ComObject $COMConnector
$connection = $connector.Connect('File="' + $InfoBase.Replace('"', '""') + '";')
$protection = Invoke-COMMethod $connection 'NewObject' @('UnsafeOperationProtectionDescription')
$protection.GetType().InvokeMember('UnsafeOperationWarnings', [Reflection.BindingFlags]::SetProperty,
    $null, $protection, @($false)) | Out-Null
$manager = Get-COMProperty $connection 'ExternalDataProcessors'
$processor = Invoke-COMMethod $manager 'Create' @([IO.Path]::GetFullPath($ExternalProcessor), $false, $protection)
. (Join-Path $PSScriptRoot 'assert-migrator-version.ps1')
Assert-MigratorVersion -Processor $processor
$result = Invoke-COMMethod $processor 'ВыполнитьСамопроверкуПакетовРегистраторов' @($connection)
$summary = [ordered]@{}
foreach ($name in @('Выполнено','Классов','Откат','Повтор','Очищено','Checkpoint')) { $summary[$name] = Get-COMProperty $result $name }
if (-not $summary.Выполнено -or -not $summary.Очищено) { throw 'Registrar batch regression failed' }
$summary | ConvertTo-Json -Compress
