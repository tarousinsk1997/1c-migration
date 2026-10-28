[CmdletBinding()]
param(
    [Parameter(Mandatory=$true)][string]$SourceInfoBase,
    [Parameter(Mandatory=$true)][string]$TargetInfoBase,
    [string]$ExternalProcessor=(Join-Path $PSScriptRoot '..\build\research-deferred-initialization\COMМиграторДанных.epf')
)
$ErrorActionPreference='Stop'
foreach($path in @($SourceInfoBase,$TargetInfoBase)) {
    if((Split-Path -Leaf ([IO.Path]::GetFullPath($path))) -notlike '.tmp-*'){throw 'Dedicated temporary bases required.'}
}
if([IO.Path]::GetFullPath($SourceInfoBase) -eq [IO.Path]::GetFullPath($TargetInfoBase)){throw 'Distinct metadata versions required.'}
function P($t,$n){return ,$t.GetType().InvokeMember($n,[Reflection.BindingFlags]::GetProperty,$null,$t,$null)}
function M($t,$n,[object[]]$a=@()){return ,$t.GetType().InvokeMember($n,[Reflection.BindingFlags]::InvokeMethod,$null,$t,$a)}
$c=New-Object -ComObject V85.COMConnector
$source=M $c Connect @('File="'+[IO.Path]::GetFullPath($SourceInfoBase)+'";')
$target=M $c Connect @('File="'+[IO.Path]::GetFullPath($TargetInfoBase)+'";')
$guard=M $target NewObject @('UnsafeOperationProtectionDescription')
$guard.GetType().InvokeMember('UnsafeOperationWarnings',[Reflection.BindingFlags]::SetProperty,$null,$guard,@($false))|Out-Null
$epf=M (P $target ExternalDataProcessors) Create @([IO.Path]::GetFullPath($ExternalProcessor),$false,$guard)
. (Join-Path $PSScriptRoot 'assert-migrator-version.ps1')
Assert-MigratorVersion -Processor $epf
$result=M $epf 'ВыполнитьСамопроверкуРегистраТолькоПриемника' (,$source)
if(-not (P $result 'Выполнено') -or (P $result 'ЗаписейИБ') -ne 0){throw 'Target-only register check failed.'}
[ordered]@{passed=$true;warnings=(P $result 'Предупреждений');writes=(P $result 'ЗаписейИБ')}|ConvertTo-Json
