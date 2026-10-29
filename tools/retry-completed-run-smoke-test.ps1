[CmdletBinding()]
param(
 [Parameter(Mandatory=$true)][string]$InfoBase,
 [Parameter(Mandatory=$true)][string]$CheckpointCopy,
 [string]$ExternalProcessor=(Join-Path $PSScriptRoot '..\build\research-deferred-initialization\COMМиграторДанных.epf')
)
$ErrorActionPreference='Stop'
if((Split-Path -Leaf $InfoBase) -notlike '.tmp-*'){throw 'Dedicated temporary base required.'}
function P($t,$n){return ,$t.GetType().InvokeMember($n,[Reflection.BindingFlags]::GetProperty,$null,$t,$null)}
function M($t,$n,[object[]]$a=@()){return ,$t.GetType().InvokeMember($n,[Reflection.BindingFlags]::InvokeMethod,$null,$t,$a)}
$before=(Get-FileHash -LiteralPath $CheckpointCopy).Hash
$c=New-Object -ComObject V85.COMConnector
$db=M $c Connect @('File="'+[IO.Path]::GetFullPath($InfoBase)+'";')
$guard=M $db NewObject @('UnsafeOperationProtectionDescription')
$guard.GetType().InvokeMember('UnsafeOperationWarnings',[Reflection.BindingFlags]::SetProperty,$null,$guard,@($false))|Out-Null
$epf=M (P $db ExternalDataProcessors) Create @([IO.Path]::GetFullPath($ExternalProcessor),$false,$guard)
. (Join-Path $PSScriptRoot 'assert-migrator-version.ps1')
Assert-MigratorVersion -Processor $epf
$r=M $epf 'ВыполнитьСамопроверкуПродолженияОшибочногоЗапуска' @([IO.Path]::GetFullPath($CheckpointCopy))
if(-not(P $r 'Выполнено') -or (P $r 'ЗаписейИБ') -ne 0){throw 'Resume regression failed.'}
if($before -ne (Get-FileHash -LiteralPath $CheckpointCopy).Hash){throw 'Checkpoint input changed.'}
[ordered]@{passed=$true;typeCheckpoints=(P $r 'ТиповСохранено');registerCheckpoints=(P $r 'РегистровСохранено');inputUnchanged=$true;writes=0}|ConvertTo-Json
