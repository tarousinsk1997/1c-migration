[CmdletBinding()]
param(
    [string]$InfoBase = 'C:\1c-dbs\.tmp-business-forms-20261001',
    [string]$SourceBase = 'C:\1c-dbs\.tmp-deferred-init-session-20260923',
    [string]$User = 'UIFormsProbe',
    [string]$ExternalProcessor = (Join-Path $PSScriptRoot '..\build\research-deferred-initialization\COMМиграторДанных.epf'),
    [switch]$OnlyReferenceRebind
)
$ErrorActionPreference = 'Stop'
foreach ($database in @($InfoBase, $SourceBase)) {
    if ((Split-Path -Leaf ([IO.Path]::GetFullPath($database))) -notlike '.tmp-*') { throw 'Isolated .tmp- database required.' }
}
function P($t,$n) { return ,$t.GetType().InvokeMember($n,[Reflection.BindingFlags]::GetProperty,$null,$t,$null) }
function M($t,$n,[object[]]$a=@()) { return ,$t.GetType().InvokeMember($n,[Reflection.BindingFlags]::InvokeMethod,$null,$t,$a) }
function S($t,$n,$v) { $t.GetType().InvokeMember($n,[Reflection.BindingFlags]::SetProperty,$null,$t,@($v)) | Out-Null }
$connector = New-Object -ComObject V85.COMConnector
$connection = $null
$source = $null
$sourceTransaction = $false
try {
    $connection = $connector.Connect('File="'+[IO.Path]::GetFullPath($InfoBase)+'";Usr="'+$User+'";')
    $source = $connector.Connect('File="'+[IO.Path]::GetFullPath($SourceBase)+'";')
    M $source SetPrivilegedMode @($true) | Out-Null
    M $source BeginTransaction | Out-Null
    $sourceTransaction = $true
    $ids = P (P $source Catalogs) 'ИдентификаторыОбъектовМетаданных'
    foreach ($fullName in @('Роль.IT_СтатОтчетность','Документ.ФормированиеЗаписейКнигиПокупок_2','Отчет.IT_АнализСчета','Справочник.Контрагенты','Роль.ИТК_Самопроверка','Документ.IT_НетТакогоОбъектаСамопроверка','Роль.ТолькоЧтение')) {
        # Pick an actual owned report from the installed target if its name changes.
        if ($fullName.StartsWith('Отчет.')) {
            $query = M $connection NewObject @('Query','ВЫБРАТЬ ПЕРВЫЕ 1 ПолноеИмя КАК Имя ИЗ Справочник.ИдентификаторыОбъектовРасширений ГДЕ ПолноеИмя ПОДОБНО "Отчет.%" И НЕ ПометкаУдаления')
            $rows = M (M $query Execute) Select
            if (-not (M $rows Next)) { throw 'Target fixture needs an active extension report.' }
            $fullName = P $rows 'Имя'
        }
        $item = M $ids CreateItem
        S (P $item DataExchange) Load $true
        S $item 'Имя' ($fullName -split '\.',2)[1]
        S $item 'ПолноеИмя' $fullName
        M $item Write | Out-Null
        if ($fullName -eq 'Роль.ТолькоЧтение') {
            $fixtureUuid = M $source XMLString @((P $item Ref))
            S $item 'Имя' '? ТолькоЧтение'
            S $item 'ПолноеИмя' ('? '+$fullName+' ('+$fixtureUuid+')')
            S $item DeletionMark $true
            M $item Write | Out-Null
        }
    }
    $extensionIds = P (P $source Catalogs) 'ИдентификаторыОбъектовРасширений'
    $item = M $extensionIds CreateItem
    S (P $item DataExchange) Load $true
    S $item 'Имя' 'ФормированиеЗаписейКнигиПокупок_2'
    S $item 'ПолноеИмя' 'Документ.ФормированиеЗаписейКнигиПокупок_2'
    M $item Write | Out-Null
    $protection = M $connection NewObject @('UnsafeOperationProtectionDescription')
    S $protection UnsafeOperationWarnings $false
    $processor = M (P $connection ExternalDataProcessors) Create @([IO.Path]::GetFullPath($ExternalProcessor),$false,$protection)
    M $processor 'УстановитьОбходСодержимогоХранилищ' @($false) | Out-Null
    $result = M $processor 'ВыполнитьСамопроверкуИдентификаторовМетаданных' @($source,(-not $OnlyReferenceRebind))
    if (-not (P $result 'Выполнено') -or (P $result 'ЗаписейИБ') -ne 0) { throw 'Native identifier rebind test failed.' }
    @{passed=$true;fixturesRolledBack=$true;checked=(P $result 'Проверено');strictRejections=(P $result 'ОтказовПроверено')} | ConvertTo-Json
} finally {
    if ($sourceTransaction) { M $source RollbackTransaction | Out-Null }
    foreach ($comObject in @($source,$connection,$connector)) {
        if ($comObject) { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($comObject) }
    }
}
