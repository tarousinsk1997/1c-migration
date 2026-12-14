[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)][string]$InfoBase,
    [Parameter(Mandatory = $true)][string]$SourceBase,
    [string]$SourceUser = '',
    [string]$ExternalProcessor = (Join-Path $PSScriptRoot '..\build\research-deferred-initialization\COMМиграторДанных.epf'),
    [string]$COMConnector = 'V85.COMConnector'
)

# The test rolls back the target transaction. Both databases must be disposable.
$ErrorActionPreference = 'Stop'
function Invoke-COMMethod($Target, [string]$Name, [object[]]$Arguments = @()) {
    return ,$Target.GetType().InvokeMember($Name, [Reflection.BindingFlags]::InvokeMethod,
        $null, $Target, $Arguments)
}
function Get-COMProperty($Target, [string]$Name) {
    return ,$Target.GetType().InvokeMember($Name, [Reflection.BindingFlags]::GetProperty,
        $null, $Target, $null)
}
if ((Split-Path -Leaf $InfoBase) -notlike ".tmp-*") { throw "Isolated .tmp-* base required" }
$connector = New-Object -ComObject $COMConnector
$connection = $connector.Connect('File="' + $InfoBase.Replace('"', '""') + '";')
$protection = Invoke-COMMethod $connection 'NewObject' @('UnsafeOperationProtectionDescription')
$protection.GetType().InvokeMember('UnsafeOperationWarnings', [Reflection.BindingFlags]::SetProperty,
    $null, $protection, @($false)) | Out-Null
$manager = Get-COMProperty $connection 'ExternalDataProcessors'
$processor = Invoke-COMMethod $manager 'Create' @([IO.Path]::GetFullPath($ExternalProcessor), $false, $protection)
. (Join-Path $PSScriptRoot 'assert-migrator-version.ps1')
Assert-MigratorVersion -Processor $processor
if ((Split-Path -Leaf $SourceBase) -notlike ".tmp-*" -or $SourceBase -eq $InfoBase) { throw "Separate .tmp-* source required" }
$source = $connector.Connect('File="' + $SourceBase.Replace('"', '""') + '";Usr="' + $SourceUser.Replace('"', '""') + '";')
if (-not (Invoke-COMMethod $processor 'ВыполнитьСамопроверкуПродолженияСГлавнымУзлом' @($source))) {
    throw 'Main node checkpoint test failed'
}
'OK: write, resume with saved node, resume after clear, final snapshot, changed map rejection, rollback.'
