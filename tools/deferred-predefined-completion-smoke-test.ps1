[CmdletBinding()]
param(
    [string]$InfoBase = 'C:\1c-dbs\.tmp-deferred-init-session-20260923',
    [string]$SourceInfoBase = 'C:\1c-dbs\.tmp-deferred-init-20260922',
    [string]$ExternalProcessor = (Join-Path $PSScriptRoot '..\build\research-deferred-initialization\COMМиграторДанных.epf')
)
$ErrorActionPreference = 'Stop'
if ((Split-Path -Leaf $InfoBase) -notlike '.tmp-deferred-init-*') { throw 'Dedicated research infobase required.' }
if ((Split-Path -Leaf $SourceInfoBase) -notlike '.tmp-deferred-init-*' -or $SourceInfoBase -eq $InfoBase) { throw 'Separate test source required.' }
function P($t, $n) { return ,$t.GetType().InvokeMember($n, [Reflection.BindingFlags]::GetProperty, $null, $t, $null) }
function M($t, $n, [object[]]$a = @()) { return ,$t.GetType().InvokeMember($n, [Reflection.BindingFlags]::InvokeMethod, $null, $t, $a) }
$c = (New-Object -ComObject 'V85.COMConnector').Connect('File="' + $InfoBase + '";')
$source = (New-Object -ComObject 'V85.COMConnector').Connect('File="' + $SourceInfoBase + '";')
$protection = M $c 'NewObject' @('UnsafeOperationProtectionDescription')
$protection.GetType().InvokeMember('UnsafeOperationWarnings', [Reflection.BindingFlags]::SetProperty, $null, $protection, @($false)) | Out-Null
Write-Host 'Loading no-init EPF'
$epf = M (P $c 'ExternalDataProcessors') 'Create' @([IO.Path]::GetFullPath($ExternalProcessor), $false, $protection)
. (Join-Path $PSScriptRoot 'assert-migrator-version.ps1')
Assert-MigratorVersion -Processor $epf
Write-Host 'Running predefined completion test'
$r = M $epf 'ВыполнитьСамопроверкуДополненияПредопределенных' @($source)
if (-not (P $r 'Выполнено')) { throw (P $r 'Ошибка') }
[ordered]@{
    passed = (P $r 'Выполнено')
    created = (P $r 'Дополнено')
    sourceDataPreserved = (P $r 'ИсходныеДанныеСохранены')
    remainingRows = (P $r 'ЗаписейПослеОтката')
} | ConvertTo-Json
