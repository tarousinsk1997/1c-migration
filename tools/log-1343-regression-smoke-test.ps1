[CmdletBinding()]
param(
    [string]$InfoBase = 'C:\1c-dbs\.tmp-deferred-init-session-20260923',
    [string]$ExternalProcessor = (Join-Path $PSScriptRoot '..\build\research-deferred-initialization\COMМиграторДанных.epf')
)
$ErrorActionPreference = 'Stop'
if ((Split-Path -Leaf ([IO.Path]::GetFullPath($InfoBase))) -notlike '.tmp-*') { throw 'Dedicated temporary infobase required.' }
function P($t,$n) { return ,$t.GetType().InvokeMember($n,[Reflection.BindingFlags]::GetProperty,$null,$t,$null) }
function S($t,$n,$v) { $t.GetType().InvokeMember($n,[Reflection.BindingFlags]::SetProperty,$null,$t,@($v)) | Out-Null }
function M($t,$n,[object[]]$a=@()) { return ,$t.GetType().InvokeMember($n,[Reflection.BindingFlags]::InvokeMethod,$null,$t,$a) }
$connector=New-Object -ComObject 'V85.COMConnector'
$connection=$connector.Connect('File="'+$InfoBase+'";')
$protection=M $connection 'NewObject' @('UnsafeOperationProtectionDescription')
S $protection 'UnsafeOperationWarnings' $false
$epf=M (P $connection 'ExternalDataProcessors') 'Create' @([IO.Path]::GetFullPath($ExternalProcessor),$false,$protection)
. (Join-Path $PSScriptRoot 'assert-migrator-version.ps1')
Assert-MigratorVersion -Processor $epf
$results=[ordered]@{}
foreach($method in @('ВыполнитьСамопроверкуФлагаЗавершения','ВыполнитьСамопроверкуПереносаБлокировкиАутентификации','ВыполнитьСамопроверкуСверкиТабличныхЧастей')) {
    $result=if($method -eq 'ВыполнитьСамопроверкуФлагаЗавершения') { M $epf $method } else { M $epf $method @($connection) }
    if(-not (P $result 'Выполнено') -or (P $result 'ЗаписейИБ') -ne 0) { throw ('Failed: '+$method) }
    $results[$method]=$true
}
# Permission matrix only: no BSP population handler is executed.
$constants=P $connection 'Constants'
$stateConstant=P $constants 'IT_СостояниеОтложеннойИнициализации'
$workingConstant=P $constants 'IT_РазрешитьНачальнуюИнициализацию'
$policy=P $connection 'IT_НачальнаяИнициализация'
M $connection 'BeginTransaction' | Out-Null
try {
    $state=M (M $stateConstant 'Get') 'Get'
    M $workingConstant 'Set' @($true) | Out-Null
    S $state 'Статус' 'Завершено'
    foreach($enabled in @($false,$true)) {
        foreach($succeeded in @($false,$true)) {
            M $state 'Insert' @('РазрешитьТиповоеЗаполнение',$enabled) | Out-Null
            M $state 'Insert' @('МиграцияЗавершенаБезОшибок',$succeeded) | Out-Null
            M $stateConstant 'Set' @((M $connection 'NewObject' @('ValueStorage',$state))) | Out-Null
            $allowed=M $policy 'РазрешеноТиповоеЗаполнениеПослеМиграции'
            if($allowed -ne ($enabled -and $succeeded)) { throw 'Incorrect startup permission matrix.' }
            $blocked=$false
            try { M $policy 'ПроверитьРазрешениеНачальногоЗаполнения' | Out-Null }
            catch { if($_.Exception.ToString() -notlike '*Повторное начальное заполнение запрещено*') {throw}; $blocked=$true }
            if($blocked -eq $allowed) { throw 'Entry guard disagrees with the persisted startup policy.' }
        }
    }
} finally { M $connection 'RollbackTransaction' | Out-Null }
$results['persistedStartupPermissionMatrix']=$true
$results | ConvertTo-Json
