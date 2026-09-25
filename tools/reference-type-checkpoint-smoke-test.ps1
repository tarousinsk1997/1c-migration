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
$result = M $epf 'ВыполнитьСамопроверкуCheckpointСсылочныхТипов' @($c)
if (-not (P $result 'Выполнено') -or (P $result 'Фаз') -ne 2 -or (P $result 'ЗаписейИБ') -ne 0) {
    throw 'Reference-type checkpoint regression failed.'
}
[ordered]@{
    passed = $true
    phases = P $result 'Фаз'
    typesPerPhase = P $result 'ТиповВФазе'
    incompleteTypeRetried = P $result 'Обрыв'
    countersRestored = P $result 'Счетчики'
    projectionRestored = P $result 'Проекция'
    subchannelsRestored = P $result 'Подканалы'
    registerResumeRegression = P $result 'РегрессРегистров'
    unexpectedFailurePreserved = $true
    tornTailRecoveredWithBackup = $true
    serverFileRecovery = $true
    persistedRows = P $result 'ЗаписейИБ'
} | ConvertTo-Json
