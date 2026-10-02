[CmdletBinding()]
param(
    [string]$InfoBase = 'C:\1c-dbs\.tmp-deferred-init-session-20260923',
    [string]$ExternalProcessor
)
$ErrorActionPreference = 'Stop'
if ((Split-Path -Leaf $InfoBase) -notlike '.tmp-deferred-init-*') { throw 'Disposable no-init database required.' }
if (-not $ExternalProcessor) { $ExternalProcessor = Join-Path $PSScriptRoot '..\build\research-deferred-initialization\COMМиграторДанных.epf' }
function P($t, $n) { return ,$t.GetType().InvokeMember($n, [Reflection.BindingFlags]::GetProperty, $null, $t, $null) }
function M($t, $n, [object[]]$a = @()) { return ,$t.GetType().InvokeMember($n, [Reflection.BindingFlags]::InvokeMethod, $null, $t, $a) }
$connector = New-Object -ComObject 'V85.COMConnector'
Write-Host 'Connecting to disposable database'
$c = $connector.Connect('File="' + $InfoBase + '";')
$protection = M $c 'NewObject' @('UnsafeOperationProtectionDescription')
$protection.GetType().InvokeMember('UnsafeOperationWarnings', [Reflection.BindingFlags]::SetProperty, $null, $protection, @($false)) | Out-Null
Write-Host 'Loading candidate processor'
$epf = M (P $c 'ExternalDataProcessors') 'Create' @([IO.Path]::GetFullPath($ExternalProcessor), $false, $protection)
. (Join-Path $PSScriptRoot 'assert-migrator-version.ps1')
Assert-MigratorVersion -Processor $epf
Write-Host 'Running completion with duplicate predefined names'
$r = M $epf 'ВыполнитьСамопроверкуДополненияСДублями'
if (-not (P $r 'Выполнено') -or (P $r 'СохраненоДублей') -ne 4 -or (P $r 'Предупреждений') -ne 2 -or (P $r 'ЗаписейПослеОтката') -ne 0) { throw 'Predefined completion with duplicates failed.' }
[ordered]@{
    passed = P $r 'Выполнено'
    sourceDuplicatesPreserved = P $r 'СохраненоДублей'
    supplemented = P $r 'Дополнено'
    warnings = P $r 'Предупреждений'
    idempotent = P $r 'Идемпотентность'
    ambiguousNewReferenceRejected = P $r 'ОтказНеоднозначнойСсылки'
    persistedRows = P $r 'ЗаписейПослеОтката'
} | ConvertTo-Json
