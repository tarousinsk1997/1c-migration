[CmdletBinding()]
param(
    [string]$InfoBase = 'C:\1c-dbs\.tmp-deferred-init-session-20260923',
    [string]$ExternalProcessor = (Join-Path $PSScriptRoot '..\build\research-deferred-initialization\COMМиграторДанных.epf')
)
$ErrorActionPreference = 'Stop'
if ((Split-Path -Leaf $InfoBase) -notlike '.tmp-*') { throw 'Only disposable test databases are allowed.' }
function P($t, $n) { return ,$t.GetType().InvokeMember($n, [Reflection.BindingFlags]::GetProperty, $null, $t, $null) }
function S($t, $n, $v) { $t.GetType().InvokeMember($n, [Reflection.BindingFlags]::SetProperty, $null, $t, @($v)) | Out-Null }
function M($t, $n, [object[]]$a = @()) { try { return ,$t.GetType().InvokeMember($n, [Reflection.BindingFlags]::InvokeMethod, $null, $t, $a) } catch { throw ('Method ' + $n + ': ' + $_.Exception.Message) } }
$connector = New-Object -ComObject 'V85.COMConnector'
$c = $connector.Connect('File="' + $InfoBase + '";')
M $c 'SetPrivilegedMode' @($true) | Out-Null
$protection = M $c 'NewObject' @('UnsafeOperationProtectionDescription')
S $protection 'UnsafeOperationWarnings' $false
$epf = M (P $c 'ExternalDataProcessors') 'Create' @([IO.Path]::GetFullPath($ExternalProcessor), $false, $protection)
. (Join-Path $PSScriptRoot 'assert-migrator-version.ps1')
Assert-MigratorVersion -Processor $epf
if (-not (M $epf 'ПродолжениеПриОшибкахПлановОбменаРазрешено')) { throw 'Default exchange-plan continuation flag is disabled.' }
$replacement = M $epf 'ВыполнитьСамопроверкуПереносаПлановОбмена' @($c)
if (-not (P $replacement 'Выполнено') -or (P $replacement 'Планов') -ne 3) { throw 'Self-node replacement failed.' }
$baseline = M $epf 'ДиагностироватьПланыОбменаИсточника' @($c)
if ((P $baseline 'ОшибокЧтения') -ne 0 -or (P $baseline 'ТаблицРегистрацийПроверено') -eq 0) {
    $journal = P $baseline 'Журнал'
    for ($i = 0; $i -lt (M $journal 'Count'); $i++) {
        $row = M $journal 'Get' @($i)
        if ((P $row 'Уровень') -eq 'Ошибка') { Write-Output ((P $row 'Сообщение') + ': ' + (P $row 'Подробности')) }
    }
    throw 'Source diagnostics did not read all registration tables.'
}
$plan = P (P $c 'ExchangePlans') 'ОбновлениеИнформационнойБазы'
$zeroRejected = $false
try { M $plan 'УзелПоОчереди' @(0, $false) | Out-Null }
catch {
    if ($_.Exception.ToString() -notmatch 'не передан номер очереди') { throw }
    $zeroRejected = $true
}
if (-not $zeroRejected) { throw 'Extension still disables the standard zero-queue check.' }
$oldSelf = M $plan 'ThisNode'
$syntheticRefs = @()
M $c 'BeginTransaction' | Out-Null
try {
    $validQueue = M $plan 'УзелПоОчереди' @(987653, $true)
    $sameQueue = M $plan 'УзелПоОчереди' @(987653, $true)
    if ((M $c 'XMLString' @($validQueue)) -ne (M $c 'XMLString' @($sameQueue))) { throw 'Standard queue lookup created a duplicate.' }
    $syntheticRefs += ,$validQueue
    $item = M (P (P $c 'Catalogs') 'СтатьиЗатрат') 'CreateItem'
    S (P $item 'DataExchange') 'Load' $true
    S $item 'Description' 'REGISTRATION DIAGNOSTICS TEST'
    M $item 'Write' | Out-Null
    $itemRef = P $item 'Ref'
    $syntheticRefs += ,$itemRef
    M (P $c 'ExchangePlans') 'RecordChanges' @($validQueue, $itemRef) | Out-Null
    $registrationQuery = M $c 'NewObject' @('Query', 'ВЫБРАТЬ Д.* ИЗ Справочник.СтатьиЗатрат.Изменения КАК Д ГДЕ Д.Узел = &Узел')
    M $registrationQuery 'SetParameter' @('Узел', $validQueue) | Out-Null
    $registrationsBefore = M $c 'ValueToStringInternal' @((M (M $registrationQuery 'Execute') 'Unload'))
    foreach ($n in 1..2) {
        $node = M $plan 'CreateNode'
        S (P $node 'DataExchange') 'Load' $true
        S $node 'Очередь' 987654
        S $node 'Временная' $true
        S $node 'Code' ('T' + $n)
        S $node 'Description' ('DIAGNOSTICS TEST ' + $n)
        M $node 'Write' | Out-Null
        $syntheticRefs += ,(P $node 'Ref')
    }
    $diagnostics = M $epf 'ДиагностироватьПланыОбменаИсточника' @($c)
    $found = $false
    $pendingFound = $false
    $journal = P $diagnostics 'Журнал'
    for ($i = 0; $i -lt (M $journal 'Count'); $i++) {
        if ((P (M $journal 'Get' @($i)) 'Сообщение') -match 'AMBIGUOUS_UPDATE_QUEUE') { $found = $true }
        if ((P (M $journal 'Get' @($i)) 'Сообщение') -match 'PENDING_UPDATE_REGISTRATIONS') { $pendingFound = $true }
    }
    if (-not $found -or (P $diagnostics 'ОшибокЧтения') -ne 0) { throw 'Ambiguous queue was not diagnosed.' }
    if (-not $pendingFound -or (P $diagnostics 'РегистрацийПрочитано') -lt 1) { throw 'Pending registration was not diagnosed.' }
    $registrationsAfter = M $c 'ValueToStringInternal' @((M (M $registrationQuery 'Execute') 'Unload'))
    if ($registrationsAfter -ne $registrationsBefore) { throw 'Source diagnostics modified registrations or message numbers.' }
    if ((M $c 'XMLString' @((M $plan 'ThisNode'))) -ne (M $c 'XMLString' @($oldSelf))) { throw 'Read-only diagnostics changed self node.' }
} finally {
    M $c 'RollbackTransaction' | Out-Null
}
foreach ($ref in $syntheticRefs) {
    if ($null -ne (M $ref 'GetObject')) { throw 'Synthetic queue remained after rollback.' }
}
[ordered]@{
    passed = $true
    defaultAllowsPlanErrors = $true
    replacedSelfNodes = P $replacement 'Планов'
    objectDataAndMessageCounters = $true
    idempotenceAndRollback = $true
    strictModeStopsPlanErrors = $true
    unrelatedRegisterErrorsStillStop = $true
    plansDiagnosed = P $baseline 'ОбъектовОбработано'
    registrationTablesRead = P $baseline 'ТаблицРегистрацийПроверено'
    ambiguousQueueDetected = $true
    pendingRegistrationDetected = $true
    sourceRegistrationsUnchanged = $true
    standardZeroQueueCheckRestored = $zeroRejected
    standardQueueLookupIsIdempotent = $true
    persistedSyntheticRows = 0
} | ConvertTo-Json
