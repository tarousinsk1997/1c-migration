[CmdletBinding()]
param(
    [string]$InfoBase = 'C:\1c-dbs\.tmp-business-forms-20261001',
    [string]$SourceBase = 'C:\1c-dbs\.tmp-deferred-init-session-20260923',
    [string]$User = 'UIFormsProbe',
    [switch]$ConflictingPlacement,
    [switch]$AllowReportMismatch,
    [string]$ExternalProcessor = (Join-Path $PSScriptRoot '..\build\report-placement-20261006\COMМиграторДанных.candidate.epf')
)
$ErrorActionPreference = 'Stop'
foreach ($database in @($InfoBase, $SourceBase)) {
    if ((Split-Path -Leaf ([IO.Path]::GetFullPath($database))) -notlike '.tmp-*') { throw 'Isolated .tmp- database required.' }
}
if ([IO.Path]::GetFullPath($InfoBase) -eq [IO.Path]::GetFullPath($SourceBase)) { throw 'Distinct databases required.' }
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
    $catalogs = P $source Catalogs
    $ids = P $catalogs 'ИдентификаторыОбъектовМетаданных'
    $cards = @{}
    Write-Output 'Preparing source metadata identifiers.'
    foreach ($fullName in @('Отчет.ОборотноСальдоваяВедомость','Подсистема.Продажи','Подсистема.it_Анализ','Отчет.РегламентированноеУведомлениеВозвратЕНП')) {
        $item = M $ids CreateItem
        S (P $item DataExchange) Load $true
        S $item 'Имя' ($fullName -split '\.',2)[1]
        S $item 'ПолноеИмя' $fullName
        M $item Write | Out-Null
        $cards[$fullName] = P $item Ref
    }
    $predefined = M (P $catalogs 'ПредопределенныеВариантыОтчетов') CreateItem
    Write-Output 'Preparing source predefined variant.'
    S (P $predefined DataExchange) Load $true
    S $predefined Description 'Report placement predefined probe'
    S $predefined 'Отчет' $cards['Отчет.ОборотноСальдоваяВедомость']
    S $predefined 'КлючВарианта' 'report-placement-probe'
    S $predefined 'Включен' $true
    $placement = M (P $predefined 'Размещение') Add
    S $placement 'Подсистема' $cards['Подсистема.it_Анализ']
    S $placement 'Важный' $true
    S $placement 'СмТакже' $true
    if ($ConflictingPlacement) {
        $placement = M (P $predefined 'Размещение') Add
        S $placement 'Подсистема' $cards['Подсистема.it_Анализ']
        S $placement 'Важный' $false
        S $placement 'СмТакже' $true
    }
    M $predefined Write | Out-Null
    $predefinedUuid = M $source XMLString @((P $predefined Ref))
    $uuids = @()
    foreach ($kind in @('inherited','explicit','archive')) {
        Write-Output ('Preparing source variant: '+$kind)
        $item = M (P $catalogs 'ВариантыОтчетов') CreateItem
        S (P $item DataExchange) Load $true
        S $item Description ('Report placement '+$kind+' probe')
        S $item 'КлючВарианта' 'report-placement-probe'
        S $item 'ТипОтчета' (P (P (P $source Enums) 'ТипыОтчетов') 'Внутренний')
        if ($kind -eq 'archive') {
            S $item 'Отчет' $cards['Отчет.РегламентированноеУведомлениеВозвратЕНП']
            S $item 'Настройки' (M $source NewObject @('ValueStorage','report-archive-settings'))
        } else {
            S $item 'Отчет' $cards['Отчет.ОборотноСальдоваяВедомость']
            S $item 'ПредопределенныйВариант' (P $predefined Ref)
            S $item 'Настройки' (M $source NewObject @('ValueStorage','report-placement-settings'))
            $placement = M (P $item 'Размещение') Add
            S $placement 'Подсистема' $cards['Подсистема.Продажи']
            S $placement 'Использование' $true
            if ($kind -eq 'explicit') {
                $placement = M (P $item 'Размещение') Add
                S $placement 'Подсистема' $cards['Подсистема.it_Анализ']
                S $placement 'Использование' $false
                S $placement 'СмТакже' $true
            }
        }
        M $item Write | Out-Null
        $uuids += M $source XMLString @((P $item Ref))
    }
    $protection = M $connection NewObject @('UnsafeOperationProtectionDescription')
    S $protection UnsafeOperationWarnings $false
    $processor = M (P $connection ExternalDataProcessors) Create @([IO.Path]::GetFullPath($ExternalProcessor),$false,$protection)
    . (Join-Path $PSScriptRoot 'assert-migrator-version.ps1')
    Assert-MigratorVersion -Processor $processor
    M $processor 'УстановитьПродолжениеПриОшибкахВариантовОтчетов' @($false) | Out-Null
    Write-Output 'Running native target projection and panel check.'
    if ($ConflictingPlacement -and $AllowReportMismatch) {
        if (-not (M $processor 'ВыполнитьСамопроверкуНеоднозначностиОтчетов' @($source))) { throw 'Ambiguity was not logged.' }
        [ordered]@{passed=$true;ambiguousPlacementWarning=$true;continued=$true}|ConvertTo-Json
        return
    }
    if ($ConflictingPlacement) {
        $rejected = $false
        try { M $processor 'ВыполнитьСамопроверкуРазмещенияОтчетовБСП' @($source,$uuids[0],$uuids[1],$uuids[2],$predefinedUuid) | Out-Null }
        catch {
            if ($_.Exception.ToString() -notlike '*Неоднозначное предопределенное размещение*') { throw }
            $rejected = $true
        }
        if (-not $rejected) { throw 'Ambiguous placement was accepted.' }
        [ordered]@{passed=$true;conflictingPlacementRejected=$true} | ConvertTo-Json
        return
    }
    $result = M $processor 'ВыполнитьСамопроверкуРазмещенияОтчетовБСП' @($source,$uuids[0],$uuids[1],$uuids[2],$predefinedUuid)
    if (-not (P $result 'Выполнено') -or (P $result 'ЗаписейПослеОтката') -ne 0) { throw 'Native BSP report placement test failed.' }
    [ordered]@{passed=$true;nativePanel=(P $result 'ШтатнаяПанель');idempotent=(P $result 'Идемпотентность');archivePreserved=(P $result 'АрхивСохранен');remainingTestRows=(P $result 'ЗаписейПослеОтката')} | ConvertTo-Json
} finally {
    if ($sourceTransaction) { M $source RollbackTransaction | Out-Null }
    foreach ($comObject in @($source,$connection,$connector)) {
        if ($comObject) { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($comObject) }
    }
}
