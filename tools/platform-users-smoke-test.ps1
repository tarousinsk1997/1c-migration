[CmdletBinding()]
param(
    [string]$SourceInfoBase = 'C:\1c-dbs\.tmp-deferred-init-first-start-20260922',
    [string]$TargetInfoBase = 'C:\1c-dbs\.tmp-deferred-init-20260922',
    [string]$ExternalProcessor = (Join-Path $PSScriptRoot '..\build\COMМиграторДанных.epf')
)
$ErrorActionPreference = 'Stop'
foreach ($basePath in @($SourceInfoBase, $TargetInfoBase)) {
    if ((Split-Path -Leaf $basePath) -notlike '.tmp-*') { throw 'Synthetic test requires dedicated .tmp- infobases.' }
}
if ([IO.Path]::GetFullPath($SourceInfoBase) -eq [IO.Path]::GetFullPath($TargetInfoBase)) { throw 'Two distinct infobases required.' }
function P($t, $n) { return ,$t.GetType().InvokeMember($n, [Reflection.BindingFlags]::GetProperty, $null, $t, $null) }
function S($t, $n, $v) { $t.GetType().InvokeMember($n, [Reflection.BindingFlags]::SetProperty, $null, $t, @($v)) | Out-Null }
function M($t, $n, [object[]]$a = @()) { return ,$t.GetType().InvokeMember($n, [Reflection.BindingFlags]::InvokeMethod, $null, $t, $a) }
$connector = New-Object -ComObject 'V85.COMConnector'
$source = $connector.Connect('File="' + $SourceInfoBase + '";')
$target = $connector.Connect('File="' + $TargetInfoBase + '";')
$testName = 'migrator-users-test-' + [guid]::NewGuid().ToString('N')
$sourceUser = $null
M $source 'BeginTransaction' | Out-Null
try {
    $sourceUser = M (P $source 'InfoBaseUsers') 'CreateUser'
    S $sourceUser 'Name' $testName
    S $sourceUser 'FullName' 'Synthetic platform user'
    S $sourceUser 'StandardAuthentication' $true
    S $sourceUser 'OSAuthentication' $false
    $adminRole = M (P (P $source 'Metadata') 'Roles') 'Find' @('АдминистраторСистемы')
    if ($null -eq $adminRole) { throw 'Full rights role required for first synthetic user.' }
    M (P $sourceUser 'Roles') 'Add' @($adminRole) | Out-Null
    Write-Host 'Synthetic source: write inside transaction'
    M $sourceUser 'Write' | Out-Null
    $card = M (P (P $source 'Catalogs') 'Пользователи') 'CreateItem'
    S (P $card 'DataExchange') 'Load' $true
    S $card 'Description' 'Synthetic BSP user'
    S $card 'ИдентификаторПользователяИБ' (P $sourceUser 'UUID')
    M $card 'Write' | Out-Null
    $protection = M $target 'NewObject' @('UnsafeOperationProtectionDescription')
    S $protection 'UnsafeOperationWarnings' $false
    $epf = M (P $target 'ExternalDataProcessors') 'Create' @([IO.Path]::GetFullPath($ExternalProcessor), $false, $protection)
    Write-Host 'Target: create / read-back / repeat / update / rollback'
    $result = M $epf 'ВыполнитьСамопроверкуЗаписиПользователейИБ' @($source, $testName)
    [ordered]@{
        passed = (P $result 'Выполнено')
        created = (P $result 'Создание')
        updated = (P $result 'Изменение')
        idempotent = (P $result 'Идемпотентность')
        bspLinkVerified = (P $result 'СвязьБСП')
        ambiguousLinkRejected = (P $result 'КонфликтСвязиОтклонен')
        anonymized = (P $result 'Анонимизация')
        remainingTestRows = (P $result 'ЗаписейПослеОтката')
    } | ConvertTo-Json
} finally {
    M $source 'RollbackTransaction' | Out-Null
}

