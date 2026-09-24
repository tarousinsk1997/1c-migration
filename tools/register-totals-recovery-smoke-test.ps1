[CmdletBinding()]
param(
    [string]$SourceInfoBase = 'C:\1c-dbs\.tmp-deferred-init-first-start-20260922',
    [string]$TargetInfoBase = 'C:\1c-dbs\.tmp-deferred-init-20260922',
    [string]$ExternalProcessor = (Join-Path $PSScriptRoot '..\build\research-deferred-initialization\COMМиграторДанных.epf')
)
$ErrorActionPreference = 'Stop'
foreach ($basePath in @($SourceInfoBase, $TargetInfoBase)) {
    if ((Split-Path -Leaf $basePath) -notlike '.tmp-*') { throw 'Dedicated test infobases required.' }
}
if ([IO.Path]::GetFullPath($SourceInfoBase) -eq [IO.Path]::GetFullPath($TargetInfoBase)) { throw 'Two distinct infobases required.' }
function P($t, $n) { return ,$t.GetType().InvokeMember($n, [Reflection.BindingFlags]::GetProperty, $null, $t, $null) }
function S($t, $n, $v) { $t.GetType().InvokeMember($n, [Reflection.BindingFlags]::SetProperty, $null, $t, @($v)) | Out-Null }
function M($t, $n, [object[]]$a = @()) { return ,$t.GetType().InvokeMember($n, [Reflection.BindingFlags]::InvokeMethod, $null, $t, $a) }
$connector = New-Object -ComObject 'V85.COMConnector'
$sourceString = 'File="' + $SourceInfoBase + '";'
$source = $connector.Connect($sourceString)
$target = $connector.Connect('File="' + $TargetInfoBase + '";')
$manager = P (P $source 'AccountingRegisters') 'Хозрасчетный'
$original = M $manager 'GetTotalsUsing'
$originalMin = M $manager 'GetMinTotalsPeriod'
$originalMax = M $manager 'GetTotalsPeriod'
try {
    M $manager 'SetTotalsUsing' @($true) | Out-Null
    $protection = M $target 'NewObject' @('UnsafeOperationProtectionDescription')
    S $protection 'UnsafeOperationWarnings' $false
    $epf = M (P $target 'ExternalDataProcessors') 'Create' @([IO.Path]::GetFullPath($ExternalProcessor), $false, $protection)
. (Join-Path $PSScriptRoot 'assert-migrator-version.ps1')
Assert-MigratorVersion -Processor $epf
    $result = M $epf 'ВыполнитьСамопроверкуВосстановленияИтогов' @($source, $sourceString)
    [ordered]@{
        passed = (P $result 'Выполнено')
        disabledTotalsRecovered = (P $result 'ПовторноеОтключениеИсправлено')
        noRedundantRecalculation = (P $result 'ЛишнегоПересчетаНет')
        turnoverQueryWorks = (P $result 'ОборотыДоступны')
        unavailableSourceHandled = (P $result 'НедоступныйИсточникОбработан')
    } | ConvertTo-Json
} finally {
    M $manager 'SetTotalsUsing' @($original) | Out-Null
    M $manager 'SetMinAndMaxTotalsPeriods' @($originalMin, $originalMax) | Out-Null
}
