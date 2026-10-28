[CmdletBinding()]
param(
    [Parameter(Mandatory=$true)][string]$InfoBase,
    [string]$ExternalProcessor=(Join-Path $PSScriptRoot '..\build\research-deferred-initialization\COMМиграторДанных.epf'),
    [string]$COMConnector='V85.COMConnector'
)
$ErrorActionPreference='Stop'
if ((Split-Path -Leaf ([IO.Path]::GetFullPath($InfoBase))) -notlike '.tmp-*') { throw 'Dedicated temporary database required.' }
function P($t,$n){return ,$t.GetType().InvokeMember($n,[Reflection.BindingFlags]::GetProperty,$null,$t,$null)}
function M($t,$n,[object[]]$a=@()){return ,$t.GetType().InvokeMember($n,[Reflection.BindingFlags]::InvokeMethod,$null,$t,$a)}
$connector=New-Object -ComObject $COMConnector
$c=$null; $source=$null; $processor=$null
try {
    $connection='File="'+[IO.Path]::GetFullPath($InfoBase)+'";'
    $c=$connector.Connect($connection)
    $source=$connector.Connect($connection)
    $protection=M $c NewObject @('UnsafeOperationProtectionDescription')
    $protection.GetType().InvokeMember('UnsafeOperationWarnings',[Reflection.BindingFlags]::SetProperty,$null,$protection,@($false))|Out-Null
    $processor=M (P $c ExternalDataProcessors) Create @([IO.Path]::GetFullPath($ExternalProcessor),$false,$protection)
    . (Join-Path $PSScriptRoot 'assert-migrator-version.ps1')
    Assert-MigratorVersion -Processor $processor
    M $processor 'ВключитьВозвратЖурналовНаКлиент'|Out-Null
    $approvedExtras=M $processor 'ВыполнитьСамопроверкуСогласованныхНачальныхДопущений' (,$source)
    if (-not (P $approvedExtras 'Выполнено') -or (P $approvedExtras 'Справочников') -ne 5 -or (P $approvedExtras 'Регистров') -ne 7 -or -not (P $approvedExtras 'Хранилище') -or -not (P $approvedExtras 'Checkpoint') -or -not (P $approvedExtras 'ПриоритетИсточника') -or -not (P $approvedExtras 'NoInitНеИзменен') -or (P $approvedExtras 'ЗаписейИБ') -ne 0) { throw 'Approved initial extras regression failed.' }
    $typedReports=M $processor 'ВыполнитьСамопроверкуМаршрутовВариантовРасширений' (,$source)
    if (-not (P $typedReports 'Выполнено') -or -not (P $typedReports 'Checkpoint') -or -not (P $typedReports 'Хранилище') -or -not (P $typedReports 'ДанныеКарточки') -or -not (P $typedReports 'NoInitНеИзменен') -or (P $typedReports 'ЗаписейИБ') -ne 0) { throw 'Typed native report route regression failed.' }
    $placement=M $processor 'ВыполнитьСамопроверкуПривязкиПланаРазмещения'
    if (-not (P $placement 'Выполнено') -or (P $placement 'Проверено') -ne 5 -or -not (P $placement 'NoInitНеИзменен') -or (P $placement 'ЗаписейИБ') -ne 0) { throw 'Frozen report placement binding regression failed.' }
    $adminIdentity=M $processor 'ВыполнитьСамопроверкуКартыЛокальногоAdmin'
    if (-not (P $adminIdentity 'Выполнено') -or (P $adminIdentity 'КонфликтовОтклонено') -ne 4 -or -not (P $adminIdentity 'Checkpoint') -or -not (P $adminIdentity 'NoInitНеИзменен') -or (P $adminIdentity 'ЗаписейИБ') -ne 0) { throw 'Local admin identity map regression failed.' }
    $accountOrder=M $processor 'ВыполнитьСамопроверкуКодаСчетаДляСверки'
    if (-not (P $accountOrder 'Выполнено') -or (P $accountOrder 'Проверено') -ne 5 -or -not (P $accountOrder 'NoInitНеИзменен') -or (P $accountOrder 'ЗаписейИБ') -ne 0) { throw 'Accepted predefined account code regression failed.' }
    $linkGroups=M $processor 'ВыполнитьСамопроверкуСсылокИПерсональныхГрупп'
    if (-not (P $linkGroups 'Выполнено') -or (P $linkGroups 'СсылкиБезФлага') -ne 2 -or -not (P $linkGroups 'NoInitНеИзменен') -or -not (P $linkGroups 'Откат') -or (P $linkGroups 'ЗаписейИБ') -ne 0) { throw 'Information links and local personal groups regression failed.' }
    $nativeExtras=M $processor 'ВыполнитьСамопроверкуНачальныхДопущений'
    if (-not (P $nativeExtras 'Выполнено') -or (P $nativeExtras 'Типов') -ne 10 -or (P $nativeExtras 'ЗаписейЗафиксировано') -ne 0) { throw 'Frozen initial extras regression failed.' }
    $exactRegisters=M $processor 'ВыполнитьСамопроверкуТочныхНачальныхРегистров' (,$source)
    if (-not (P $exactRegisters 'Выполнено') -or (P $exactRegisters 'Регистров') -ne 9 -or (P $exactRegisters 'ЗаписейЗафиксировано') -ne 0) { throw 'Exact initial registers regression failed.' }
    $exactGuard=M $processor 'ВыполнитьСамопроверкуТочнойКопииКорреспонденций'
    if (-not (P $exactGuard 'Выполнено') -or -not (P $exactGuard 'Откат')) { throw 'Incomplete source cleanup guard failed.' }
    $expanded=M $processor 'ВыполнитьСамопроверкуРасширенногоОбзора' (,$source)
    if (-not (P $expanded 'Выполнено') -or (P $expanded 'ТиповРегистров') -ne 9 -or (P $expanded 'ЗаписейИБ') -ne 0) { throw 'Expanded mapping diagnosis failed.' }
    $admission=M $processor 'ВыполнитьСамопроверкуДопускаНачальныхСсылок'
    if (-not (P $admission 'Выполнено') -or (P $admission 'Проверено') -ne 64 -or (P $admission 'ЗаписейИБ') -ne 0) { throw 'Initial reference admission flags regression failed.' }
    $keys=M $processor 'ВыполнитьСамопроверкуИсправленныхНачальныхКлючей'
    if (-not (P $keys 'Выполнено') -or (P $keys 'Ключей') -ne 20 -or (P $keys 'ЗаписейИБ') -ne 0) { throw 'Initial key fixes regression failed.' }
    $review=M $processor 'ВыполнитьСамопроверкуСбораПроблемСопоставления' (,$source)
    if (-not (P $review 'Выполнено') -or (P $review 'Типов') -ne 3 -or (P $review 'ЗаписейИБ') -ne 0) { throw 'Mapping review regression failed.' }
    $strict=M $processor 'ВыполнитьСамопроверкуСтрогостиObjectData'
    if (-not (P $strict 'Выполнено')) { throw 'ObjectData strictness regression failed.' }
    $frozen=M $processor 'ВыполнитьСамопроверкуФиксированнойКарты'
    $frozenResult=M $c ValueFromStringInternal @($frozen)
    if (-not (P $frozenResult 'CheckpointПроверен')) { throw 'Frozen map regression failed.' }
    [ordered]@{passed=$true;approvedExtraCatalogs=(P $approvedExtras 'Справочников');approvedExtraRegisters=(P $approvedExtras 'Регистров');globalDedupStorage=(P $approvedExtras 'Хранилище');informationLinksWithoutFlag=(P $linkGroups 'СсылкиБезФлага');personalGroups=(P $linkGroups 'ПерсональныеГруппы');noInitUnchanged=(P $linkGroups 'NoInitНеИзменен');nativeExtraTypes=(P $nativeExtras 'Типов');exactInitialRegisters=(P $exactRegisters 'Регистров');keyTypes=(P $keys 'Ключей');incompleteCopyRejected=$true;rolledBack=$true;expandedDiagnosis=$true;diagnosedRegisterTypes=(P $expanded 'ТиповРегистров');initialAdmissionScenarios=(P $admission 'Проверено');problemTypes=(P $review 'Типов');queries=(P $review 'Запросов');duplicatesRejected=(P $review 'Конфликты');strictScenarios=(P $strict 'Проверено');checkpoint=$true;databaseWrites=(P $review 'ЗаписейИБ')}|ConvertTo-Json
} finally {
    foreach($item in @($processor,$source,$c,$connector)) {
        if($null -ne $item -and [Runtime.InteropServices.Marshal]::IsComObject($item)){[Runtime.InteropServices.Marshal]::FinalReleaseComObject($item)|Out-Null}
    }
}
