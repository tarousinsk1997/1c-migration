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
if (-not (M $epf 'КонтрольОшибокМиграцииВключен')) { throw 'Stop flag is not enabled by default.' }
M $epf 'ВключитьВозвратЖурналовНаКлиент' | Out-Null
$constant = P (P $c 'Constants') 'IT_РазрешитьНачальнуюИнициализацию'
$before = M $constant 'Get'
M $epf 'УстановитьПринудительноеЗавершениеИнициализации' @($true) | Out-Null
$result = M $epf 'ВыполнитьСамопроверкуОстановкиМиграции'
if (-not (P $result 'Выполнено') -or (P $result 'Остановлено') -ne 10) { throw 'Required-phase stop regression failed.' }
if ((M $constant 'Get') -ne $before) { throw 'Failure checks changed the initialization constant.' }
if (-not (M $epf 'КонтрольОшибокМиграцииВключен')) { throw 'Self-test did not restore the flag.' }
$objectData = M $epf 'ВыполнитьСамопроверкуСтрогостиObjectData'
if (-not (P $objectData 'Выполнено') -or (P $objectData 'Проверено') -ne 28) { throw 'ObjectData strict stop failed.' }
$empty = M $epf 'ВыполнитьСамопроверкуПустотыПриемника'
if (-not (P $empty 'Выполнено') -or (P $empty 'ЗаписейИБ') -ne 0) { throw 'Empty-target guard regression failed.' }
$marker = P (P $c 'Constants') 'IT_ВерсияМигратора'
$markerBefore = M $marker 'Get'
$versionTest = M $epf 'ВыполнитьСамопроверкуВерсииЗавершеннойМиграции'
if (-not (P $versionTest 'Выполнено') -or (M $marker 'Get') -ne $markerBefore -or (M $constant 'Get') -ne $before) {
    throw 'Migration-version marker test failed or did not roll back.'
}
[ordered]@{
    passed = $true
    objectDataCases = P $objectData 'Проверено'
    defaultEnabled = $true
    failedContextsStopped = P $result 'Остановлено'
    agreedProjectionAllowed = P $result 'ПроекцияРазрешена'
    disabledFlagAllowsContinuation = P $result 'ОтключениеПроверено'
    initializationConstantUnchanged = $true
    emptyTargetTypesChecked = P $empty 'ПровереноТипов'
    dirtyTargetRejectedBeforeSourceConnection = P $empty 'ИсточникНеОткрывался'
    stopReasonDeliveredToForm = P $empty 'ПричинаПереданаФорме'
    versionRecordedOnlyAfterWorkingMode = $true
    persistedSyntheticRows = 0
} | ConvertTo-Json
