[CmdletBinding()]
param(
    [string]$SourceInfoBase = 'C:\1c-dbs\.tmp-deferred-init-first-start-20260922',
    [string]$TargetInfoBase = 'C:\1c-dbs\.tmp-deferred-init-20260922',
    [string]$ExternalProcessor = (Join-Path $PSScriptRoot '..\build\research-deferred-initialization\COMМиграторДанных.epf')
)
$ErrorActionPreference = 'Stop'
foreach ($basePath in @($SourceInfoBase, $TargetInfoBase)) {
    if ((Split-Path -Leaf $basePath) -notlike '.tmp-*') { throw 'Synthetic test requires dedicated .tmp- infobases.' }
}
if ([IO.Path]::GetFullPath($SourceInfoBase) -eq [IO.Path]::GetFullPath($TargetInfoBase)) { throw 'Two distinct infobases required.' }
function P($t, $n) { return ,$t.GetType().InvokeMember($n, [Reflection.BindingFlags]::GetProperty, $null, $t, $null) }
function S($t, $n, $v) { $t.GetType().InvokeMember($n, [Reflection.BindingFlags]::SetProperty, $null, $t, @($v)) | Out-Null }
function M($t, $n, [object[]]$a = @()) { return ,$t.GetType().InvokeMember($n, [Reflection.BindingFlags]::InvokeMethod, $null, $t, $a) }
$connector = New-Object -ComObject 'V85.COMConnector'
$source = $connector.Connect('File="' + $SourceInfoBase + '";')
$target = $connector.Connect('File="' + $TargetInfoBase + '";')
$protection = M $target 'NewObject' @('UnsafeOperationProtectionDescription')
S $protection 'UnsafeOperationWarnings' $false
$epf = M (P $target 'ExternalDataProcessors') 'Create' @([IO.Path]::GetFullPath($ExternalProcessor), $false, $protection)
. (Join-Path $PSScriptRoot 'assert-migrator-version.ps1')
Assert-MigratorVersion -Processor $epf
M $epf 'ВключитьВозвратЖурналовНаКлиент' | Out-Null
$result = M $epf 'ВыполнитьСамопроверкуЗавершенияПроекцииРегистров' @($source)
[ordered]@{passed=(P $result 'Выполнено'); persistedRows=(P $result 'ЗаписейИБ')} | ConvertTo-Json
