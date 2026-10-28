[CmdletBinding()]
param(
    [Parameter(Mandatory=$true)][string]$InfoBase,
    [string]$ExternalProcessor=(Join-Path $PSScriptRoot '..\build\research-deferred-initialization\COMМиграторДанных.epf'),
    [string]$COMConnector='V85.COMConnector'
)
$ErrorActionPreference='Stop'
if ((Split-Path -Leaf ([IO.Path]::GetFullPath($InfoBase))) -notlike '.tmp-*') { throw 'Dedicated temporary database required.' }
function P($target,$name){return ,$target.GetType().InvokeMember($name,[Reflection.BindingFlags]::GetProperty,$null,$target,$null)}
function M($target,$name,[object[]]$arguments=@()){return ,$target.GetType().InvokeMember($name,[Reflection.BindingFlags]::InvokeMethod,$null,$target,$arguments)}
$connector=New-Object -ComObject $COMConnector
$connection=$null; $source=$null; $processor=$null; $protection=$null; $result=$null
try {
    $connectionString='File="'+[IO.Path]::GetFullPath($InfoBase)+'";'
    $connection=$connector.Connect($connectionString)
    $source=$connector.Connect($connectionString)
    $protection=M $connection NewObject @('UnsafeOperationProtectionDescription')
    $protection.GetType().InvokeMember('UnsafeOperationWarnings',[Reflection.BindingFlags]::SetProperty,$null,$protection,@($false))|Out-Null
    $processor=M (P $connection ExternalDataProcessors) Create @([IO.Path]::GetFullPath($ExternalProcessor),$false,$protection)
    . (Join-Path $PSScriptRoot 'assert-migrator-version.ps1')
    Assert-MigratorVersion -Processor $processor
    $result=M $processor 'ВыполнитьСамопроверкуОбъектовСовместимости' (,$source)
    if (-not (P $result 'Выполнено') -or (P $result 'Проверено') -ne 4 -or -not (P $result 'Константа') -or -not (P $result 'Откат') -or (P $result 'ЗаписейИБ') -ne 0) { throw 'Restored compatibility metadata regression failed.' }
    [ordered]@{passed=$true;enumValues=2;testedModes=2;constantReadBack=$true;rolledBack=$true;persistedFixtureRows=0}|ConvertTo-Json
} finally {
    foreach($item in @($result,$processor,$protection,$source,$connection,$connector)) {
        if ($null -ne $item -and [Runtime.InteropServices.Marshal]::IsComObject($item)) { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($item) }
    }
}
