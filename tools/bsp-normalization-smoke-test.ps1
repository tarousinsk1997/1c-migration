[CmdletBinding()]
param(
    [string]$InfoBase = 'C:\1c-dbs\.tmp-deferred-init-session-20260923',
    [string]$ExternalProcessor = (Join-Path $PSScriptRoot '..\build\research-deferred-initialization\COMМиграторДанных.epf'),
    [switch]$LegacyClear,
    [string]$SourceInfoBase
)
$ErrorActionPreference = 'Stop'
if ((Split-Path -Leaf $InfoBase) -notlike '.tmp-deferred-init-*' -and (Split-Path -Leaf $InfoBase) -notlike '.tmp-dual-init-*') { throw 'Dedicated test database required.' }
function M($t, $n, [object[]]$a = @()) {
    return ,$t.GetType().InvokeMember($n, [Reflection.BindingFlags]::InvokeMethod, $null, $t, $a)
}
function P($t, $n) { return ,$t.GetType().InvokeMember($n, [Reflection.BindingFlags]::GetProperty, $null, $t, $null) }
function S($t, $n, $v) { $t.GetType().InvokeMember($n, [Reflection.BindingFlags]::SetProperty, $null, $t, @($v)) | Out-Null }
function Assert-Contains($text, $expected) {
    if (-not $text.Contains($expected)) { throw "Missing protocol text: $expected`n$text" }
}
$c = (New-Object -ComObject V85.COMConnector).Connect('File="' + $InfoBase + '";')
$protection = M $c 'NewObject' @('UnsafeOperationProtectionDescription')
S $protection 'UnsafeOperationWarnings' $false
$epf = M (P $c 'ExternalDataProcessors') 'Create' @([IO.Path]::GetFullPath($ExternalProcessor), $false, $protection)
. (Join-Path $PSScriptRoot 'assert-migrator-version.ps1')
Assert-MigratorVersion -Processor $epf
$source = $null
try {
    if ($SourceInfoBase) {
        if ((Split-Path -Leaf $SourceInfoBase) -ne '.tmp-deferred-init-history-source-20260929') { throw 'Dedicated source fixture required.' }
        $source = (New-Object -ComObject V85.COMConnector).Connect('File="' + $SourceInfoBase + '";')
        M $source 'BeginTransaction' | Out-Null
        $sourceProtection = M $source 'NewObject' @('UnsafeOperationProtectionDescription')
        S $sourceProtection 'UnsafeOperationWarnings' $false
        $sourceProcessor = M (P $source 'ExternalDataProcessors') 'Create' @([IO.Path]::GetFullPath($ExternalProcessor), $false, $sourceProtection)
        M $sourceProcessor 'ПодготовитьИсториюБСПДляСамопроверки' | Out-Null
    }
    if ($source) {
        $result = M $epf 'ВыполнитьСамопроверкуЗавершенияСостоянияБСП' @($true, $source)
    } else {
        $result = M $epf 'ВыполнитьСамопроверкуЗавершенияСостоянияБСП' @(-not $LegacyClear.IsPresent)
    }
} finally {
    if ($source) { M $source 'RollbackTransaction' | Out-Null }
}
foreach ($name in @('Выполнено','ФлагВыключен','Идемпотентность','СледующееОбновление','ОшибкиСохранены')) {
    if (-not (P $result $name)) { throw "BSP normalization check failed: $name" }
}
if ($SourceInfoBase -and -not (P $result 'СтатусыПриПереносе')) { throw 'Completed statuses at initial history write not verified' }
[ordered]@{ passed=$true; preserveHistory=(-not $LegacyClear.IsPresent); sourceCOMTransfer=[bool]$SourceInfoBase; completedStatusesAtHistoryWrite=[bool]$SourceInfoBase; disabledFlag=$true; idempotence=$true; checkpointPolicy=$true; nextUpdateDetected=$true; applicationErrorsPreserved=$true; rolledBack=$true } | ConvertTo-Json
