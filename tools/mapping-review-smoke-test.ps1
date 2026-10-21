[CmdletBinding()]
param(
    [Parameter(Mandatory=$true)][string]$InfoBase,
    [string]$ExternalProcessor=(Join-Path $PSScriptRoot '..\build\research-deferred-initialization\COMМиграторДанных.epf'),
    [string]$COMConnector='V85.COMConnector'
)
$ErrorActionPreference='Stop'
if ((Split-Path -Leaf ([IO.Path]::GetFullPath($InfoBase))) -notlike '.tmp-*') { throw 'Dedicated temporary database required.' }
function P($t,$n){return ,$t.GetType().InvokeMember($n,[Reflection.BindingFlags]::GetProperty,$null,$t,$null)}
function M($t,$n,[object[]]$a=@()){return ,$t.GetType().InvokeMember($n,[Reflection.BindingFlags]::InvokeMethod,$null,$t,$a)}
$connector=New-Object -ComObject $COMConnector
$c=$null; $source=$null; $processor=$null
try {
    $connection='File="'+[IO.Path]::GetFullPath($InfoBase)+'";'
    $c=$connector.Connect($connection)
    $source=$connector.Connect($connection)
    $protection=M $c NewObject @('UnsafeOperationProtectionDescription')
    $protection.GetType().InvokeMember('UnsafeOperationWarnings',[Reflection.BindingFlags]::SetProperty,$null,$protection,@($false))|Out-Null
    $processor=M (P $c ExternalDataProcessors) Create @([IO.Path]::GetFullPath($ExternalProcessor),$false,$protection)
    . (Join-Path $PSScriptRoot 'assert-migrator-version.ps1')
    Assert-MigratorVersion -Processor $processor
    M $processor 'ВключитьВозвратЖурналовНаКлиент'|Out-Null
    $keys=M $processor 'ВыполнитьСамопроверкуИсправленныхНачальныхКлючей'
    if (-not (P $keys 'Выполнено') -or (P $keys 'Ключей') -ne 6 -or (P $keys 'ЗаписейИБ') -ne 0) { throw 'Initial key fixes regression failed.' }
    $review=M $processor 'ВыполнитьСамопроверкуСбораПроблемСопоставления' (,$source)
    if (-not (P $review 'Выполнено') -or (P $review 'Типов') -ne 3 -or (P $review 'ЗаписейИБ') -ne 0) { throw 'Mapping review regression failed.' }
    $strict=M $processor 'ВыполнитьСамопроверкуСтрогостиObjectData'
    if (-not (P $strict 'Выполнено')) { throw 'ObjectData strictness regression failed.' }
    $frozen=M $processor 'ВыполнитьСамопроверкуФиксированнойКарты'
    $frozenResult=M $c ValueFromStringInternal @($frozen)
    if (-not (P $frozenResult 'CheckpointПроверен')) { throw 'Frozen map regression failed.' }
    [ordered]@{passed=$true;problemTypes=(P $review 'Типов');queries=(P $review 'Запросов');duplicatesRejected=(P $review 'Конфликты');strictScenarios=(P $strict 'Проверено');checkpoint=$true;databaseWrites=(P $review 'ЗаписейИБ')}|ConvertTo-Json
} finally {
    foreach($item in @($processor,$source,$c,$connector)) {
        if($null -ne $item -and [Runtime.InteropServices.Marshal]::IsComObject($item)){[Runtime.InteropServices.Marshal]::FinalReleaseComObject($item)|Out-Null}
    }
}
