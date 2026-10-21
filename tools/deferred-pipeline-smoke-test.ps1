[CmdletBinding()]
param(
    [string]$InfoBase = 'C:\1c-dbs\.tmp-deferred-init-20260922',
    [string]$ExternalProcessor = (Join-Path $PSScriptRoot '..\build\research-deferred-initialization\COMМиграторДанных.epf')
)
$ErrorActionPreference = 'Stop'
if ((Split-Path -Leaf $InfoBase) -notlike '.tmp-deferred-init-*' -and (Split-Path -Leaf $InfoBase) -notlike '.tmp-dual-init-*') {
    throw 'Тест разрешен только в отдельной тестовой ИБ с подавленной инициализацией.'
}
function P($t, $n) {
    return ,$t.GetType().InvokeMember($n, [Reflection.BindingFlags]::GetProperty, $null, $t, $null)
}
function M($t, $n, [object[]]$a = @()) {
    return ,$t.GetType().InvokeMember($n, [Reflection.BindingFlags]::InvokeMethod, $null, $t, $a)
}
$connector = New-Object -ComObject 'V85.COMConnector'
$c = $connector.Connect('File="' + $InfoBase + '";')
$protection = M $c 'NewObject' @('UnsafeOperationProtectionDescription')
$protection.GetType().InvokeMember('UnsafeOperationWarnings', [Reflection.BindingFlags]::SetProperty, $null, $protection, @($false)) | Out-Null
$epf = M (P $c 'ExternalDataProcessors') 'Create' @([IO.Path]::GetFullPath($ExternalProcessor), $false, $protection)
. (Join-Path $PSScriptRoot 'assert-migrator-version.ps1')
Assert-MigratorVersion -Processor $epf
$mode = M $epf 'НачальнаяИнициализацияОтложена'
if (-not $mode) { throw 'Режим с подавленной инициализацией не обнаружен.' }
$shells = M $epf 'ВыполнитьСамопроверкуИсходныхUUID' @($c)
if (-not (P $shells 'Выполнено')) { throw 'Проверка оболочек не выполнена.' }
$storage = M $epf 'ВыполнитьСамопроверкуРежимовХранилища' @($c)
if (-not (P $storage 'Выполнено')) { throw 'Не проверены контейнеры.' }
$actions = M $epf 'ВыполнитьСамопроверкуДействийЗавершения' @($c)
if (-not (P $actions 'Выполнено')) { throw 'Не проверены остаточные действия.' }
M $epf 'ВключитьВозвратЖурналовНаКлиент' | Out-Null
$bad = M $c 'NewObject' @('Structure', 'ЕстьОшибки,ПокрытиеФазыПолное', $true, $false)
$contexts = M $c 'NewObject' @('Structure', 'ReferenceShells', $bad)
$mapping = M $epf 'СоздатьТаблицуСоответствий'
M $epf 'УстановитьПринудительноеЗавершениеИнициализации' @($false) | Out-Null
$final = M $epf 'ВыполнитьЗавершениеОтложеннойИнициализации' @($c, $mapping, $contexts, 'research-finalization-negative-test')
if (-not (P $final 'ЕстьОшибки') -or (P $final 'ПокрытиеФазыПолное')) { throw 'Ошибочные фазы не запретили завершение.' }
$constant = P (P $c 'Constants') 'IT_РазрешитьНачальнуюИнициализацию'
if (M $constant 'Get') { throw 'Отрицательная проверка разрешила инициализацию.' }
[ordered]@{
    passed = $true
    sourceUuidShells = $true
    predefinedClasses = (P $shells 'КлассовПредопределенных')
    preservedServiceNames = (P $shells 'СлужебныеИмена')
    objectData = (P $shells 'ПроверенаЗаписьObjectData')
    idempotence = (P $shells 'Идемпотентность')
    predefinedConflictRejected = (P $shells 'КонфликтОтклонен')
    persistedSyntheticRows = (P $shells 'ЗаписейПослеОтката')
    valueStorageAsIs = $true
    finalizationActions = $true
    checkedReferenceTypes = (P $actions 'ПроверенныхСсылочныхТипов')
    incompleteFinalizationRejected = $true
} | ConvertTo-Json
