[CmdletBinding()]
param(
    [Parameter(Mandatory=$true)][string]$InfoBase,
    [Parameter(Mandatory=$true)][string]$SourceBase,
    [string]$User='',
    [string]$ExternalProcessor=(Join-Path $PSScriptRoot '..\build\research-deferred-initialization\COMМиграторДанных.epf')
)
$ErrorActionPreference='Stop'
foreach($path in @($InfoBase,$SourceBase)) {
    if((Split-Path -Leaf ([IO.Path]::GetFullPath($path))) -notlike '.tmp-dual-init-*') { throw 'Dedicated temporary databases required.' }
}
if([IO.Path]::GetFullPath($InfoBase) -eq [IO.Path]::GetFullPath($SourceBase)) { throw 'Distinct databases required.' }
function P($t,$n){return ,$t.GetType().InvokeMember($n,[Reflection.BindingFlags]::GetProperty,$null,$t,$null)}
function M($t,$n,[object[]]$a=@()){return ,$t.GetType().InvokeMember($n,[Reflection.BindingFlags]::InvokeMethod,$null,$t,$a)}
$connector=New-Object -ComObject V85.COMConnector
try {
    $source=M $connector Connect @('File="'+[IO.Path]::GetFullPath($SourceBase)+'";')
    $connection='File="'+[IO.Path]::GetFullPath($InfoBase)+'";'
    if($User) { $connection+='Usr="'+$User.Replace('"','""')+'";' }
    $target=M $connector Connect @($connection)
    $guard=M $target NewObject @('UnsafeOperationProtectionDescription')
    $guard.GetType().InvokeMember('UnsafeOperationWarnings',[Reflection.BindingFlags]::SetProperty,$null,$guard,@($false))|Out-Null
    $processor=M (P $target ExternalDataProcessors) Create @([IO.Path]::GetFullPath($ExternalProcessor),$false,$guard)
    . (Join-Path $PSScriptRoot 'assert-migrator-version.ps1')
    Assert-MigratorVersion -Processor $processor
    M $processor 'ВключитьВозвратЖурналовНаКлиент'|Out-Null
    $result=M $processor 'ВыполнитьСамопроверкуОставшихсяНачальныхРешений' (,$source)
    if(-not (P $result 'Выполнено') -or -not (P $result 'NoInitНеИзменен') -or -not (P $result 'Откат') -or (P $result 'ЗаписейЗафиксировано') -ne 0) { throw 'Remaining initial decisions regression failed.' }
    $mode=M $processor 'ПолучитьВыбранныйРежимМиграции'
    $inventoryTypes=0
    if($mode -eq 'СИнициализацией') {
        if(-not (P $result 'ШтатныеПрава')) { throw 'Native access rebuild was skipped on initialized stand.' }
        $inventory=M $target ValueFromStringInternal @((M $processor 'ВыполнитьСамопроверкуНачальногоСостава'))
        $inventoryTypes=P $inventory 'Типов'
        if((P $inventory 'Отказов') -ne 4 -or (P $inventory 'ЗаписейИБ') -ne 0) { throw 'Actual initialized inventory v3 validation failed.' }
    }
    [ordered]@{passed=$true;mode=$mode;inventoryTypes=$inventoryTypes;deletedCharacteristics=(P $result 'ПВХ');distinctCalculationKinds=(P $result 'Начисления');deepRegisterCheck=(P $result 'ГлубокаяСверка');nativeAccessRebuild=(P $result 'ШтатныеПрава');noInitUnchanged=$true;rolledBack=$true;persistedFixtureRows=0}|ConvertTo-Json
} finally {
    foreach($item in @($result,$processor,$guard,$target,$source,$connector)) {
        if($null -ne $item -and [Runtime.InteropServices.Marshal]::IsComObject($item)){[Runtime.InteropServices.Marshal]::FinalReleaseComObject($item)|Out-Null}
    }
}
