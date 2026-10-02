[CmdletBinding()]
param(
    [string]$InfoBase = 'C:\1c-dbs\.tmp-deferred-init-session-20260923',
    [string]$SourceInfoBase = 'C:\1c-dbs\.tmp-deferred-init-history-source-20260929',
    [string]$ExternalProcessor
)
$ErrorActionPreference = 'Stop'
if ((Split-Path -Leaf $InfoBase) -notlike '.tmp-deferred-init-*' -or (Split-Path -Leaf $SourceInfoBase) -notlike '.tmp-deferred-init-*' -or $InfoBase -eq $SourceInfoBase) { throw 'Two separate disposable databases required.' }
if (-not $ExternalProcessor) { $ExternalProcessor = Join-Path $PSScriptRoot '..\build\research-deferred-initialization\COMМиграторДанных.epf' }
function P($t, $n) { return ,$t.GetType().InvokeMember($n, [Reflection.BindingFlags]::GetProperty, $null, $t, $null) }
function M($t, $n, [object[]]$a = @()) { return ,$t.GetType().InvokeMember($n, [Reflection.BindingFlags]::InvokeMethod, $null, $t, $a) }
Write-Host 'Connecting to two disposable databases'
$c = (New-Object -ComObject 'V85.COMConnector').Connect('File="' + $InfoBase + '";')
$source = (New-Object -ComObject 'V85.COMConnector').Connect('File="' + $SourceInfoBase + '";')
$protection = M $c 'NewObject' @('UnsafeOperationProtectionDescription')
$protection.GetType().InvokeMember('UnsafeOperationWarnings', [Reflection.BindingFlags]::SetProperty, $null, $protection, @($false)) | Out-Null
Write-Host 'Loading candidate processor'
$epf = M (P $c 'ExternalDataProcessors') 'Create' @([IO.Path]::GetFullPath($ExternalProcessor), $false, $protection)
. (Join-Path $PSScriptRoot 'assert-migrator-version.ps1')
Assert-MigratorVersion -Processor $epf
Write-Host 'Testing predefined merge, references, nested storages and checkpoint'
$r = M $epf 'ВыполнитьСамопроверкуОбъединенияДублей' @($source)
if (-not (P $r 'Выполнено') -or (P $r 'ЗаписейИБ') -ne 0) { throw 'Predefined merge test failed.' }
[ordered]@{
    passed = P $r 'Выполнено'
    modes = P $r 'Режимов'
    nestedStorages = P $r 'ВложенныеХранилища'
    idempotent = P $r 'Идемпотентность'
    checkpoint = P $r 'Checkpoint'
    storageKeyCollisionRejected = P $r 'КоллизияОтклонена'
    untypedReferenceRejected = P $r 'НеясныйТипОтклонен'
    persistedRows = P $r 'ЗаписейИБ'
} | ConvertTo-Json
