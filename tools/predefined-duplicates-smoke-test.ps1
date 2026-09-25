[CmdletBinding()]
param(
    [string]$InfoBase = 'C:\1c-dbs\.tmp-deferred-init-session-20260923',
    [string]$ExternalProcessor = (Join-Path $PSScriptRoot '..\build\research-deferred-initialization\COMМиграторДанных.epf')
)
$ErrorActionPreference = 'Stop'
if ((Split-Path -Leaf $InfoBase) -notlike '.tmp-*') { throw 'Only disposable test databases are allowed.' }
function P($t, $n) { return ,$t.GetType().InvokeMember($n, [Reflection.BindingFlags]::GetProperty, $null, $t, $null) }
function M($t, $n, [object[]]$a = @()) { return ,$t.GetType().InvokeMember($n, [Reflection.BindingFlags]::InvokeMethod, $null, $t, $a) }
$connector = New-Object -ComObject 'V85.COMConnector'
$c = $connector.Connect('File="' + $InfoBase + '";')
$protection = M $c 'NewObject' @('UnsafeOperationProtectionDescription')
$protection.GetType().InvokeMember('UnsafeOperationWarnings', [Reflection.BindingFlags]::SetProperty, $null, $protection, @($false)) | Out-Null
$epf = M (P $c 'ExternalDataProcessors') 'Create' @([IO.Path]::GetFullPath($ExternalProcessor), $false, $protection)
. (Join-Path $PSScriptRoot 'assert-migrator-version.ps1')
Assert-MigratorVersion -Processor $epf
if (M $epf 'КонтрольДублейПредопределенныхВключен') { throw 'Default flag must be false.' }
$result = M $epf 'ВыполнитьСамопроверкуДублейПредопределенных' @($c)
if (-not (P $result 'Выполнено') -or (P $result 'ЗаписейИБ') -ne 0) { throw 'Duplicate migration smoke failed.' }
[ordered]@{
 passed = $true
 version = M $epf 'ВерсияМигратора'
 objects = P $result 'Объектов'
 idempotence = P $result 'Идемпотентность'
 storageAsIs = P $result 'ХранилищеAsIs'
 strictRejection = P $result 'СтрогийОтказ'
 checkpoint = P $result 'Checkpoint'
 persistedRows = P $result 'ЗаписейИБ'
} | ConvertTo-Json
