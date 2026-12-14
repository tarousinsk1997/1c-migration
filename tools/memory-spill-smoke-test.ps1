[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)][string]$InfoBase,
    [string]$ExternalProcessor = (Join-Path $PSScriptRoot '..\build\research-deferred-initialization\COMМиграторДанных.epf'),
    [string]$COMConnector = 'V85.COMConnector'
)

# Synthetic, no writes to the infobase. Only use an isolated runtime copy.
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
$result = Invoke-COMMethod $processor 'ВыполнитьСамопроверкуДисковогоИндекса' @()
$summary = [ordered]@{}
foreach ($name in @('Записано','Прочитано','Расхождений','НаДиске','ВПамяти')) {
    $summary[$name] = Get-COMProperty $result $name
}
if ($summary.Записано -ne 6 -or $summary.Прочитано -lt 7 -or $summary.Расхождений -ne 2) {
    throw 'Disk index or multiset comparison failed'
}
$summary.memory = (Get-COMProperty $result 'ПамятьJSON') | ConvertFrom-Json
$summary | ConvertTo-Json -Depth 6 -Compress
