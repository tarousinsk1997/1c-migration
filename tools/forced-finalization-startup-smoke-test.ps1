[CmdletBinding()]
param(
    [string]$SourceInfoBase = 'C:\1c-dbs\.tmp-deferred-init-first-start-20260922',
    [string]$TemplateInfoBase = 'C:\1c-dbs\.tmp-deferred-init-first-start-20260922',
    [string]$TargetInfoBase = 'C:\1c-dbs\.tmp-deferred-init-finalization-20260924',
    [string]$ExternalProcessor = (Join-Path $PSScriptRoot '..\build\research-deferred-initialization\COMМиграторДанных.epf'),
    [string]$Probe = 'C:\gitlab-repos\buh_migration\build\research-deferred-initialization\NoInitStartupProbe.epf',
    [string]$Platform = 'C:\Program Files\1cv8\8.5.1.1343\bin\1cv8c.exe'
)
$ErrorActionPreference = 'Stop'
foreach ($path in @($SourceInfoBase,$TemplateInfoBase,$TargetInfoBase)) {
    if ((Split-Path -Leaf ([IO.Path]::GetFullPath($path))) -notlike '.tmp-deferred-init-*') { throw 'Dedicated test databases required.' }
}
if (Test-Path -LiteralPath $TargetInfoBase) { throw 'Fresh target directory required; existing test databases are never overwritten.' }
New-Item -ItemType Directory -Path $TargetInfoBase | Out-Null
Copy-Item -LiteralPath (Join-Path $TemplateInfoBase '1Cv8.1CD') -Destination (Join-Path $TargetInfoBase '1Cv8.1CD')
# Template has the source predefined UUIDs. Install the current guard before any session.
$designer = Join-Path (Split-Path -Parent $Platform) '1cv8.exe'
foreach ($extension in @(
    @{ Name='IT_ОсновноеРасширение'; File='C:\gitlab-repos\buh_migration\build\research-deferred-initialization\IT_ОсновноеРасширение.cfe' },
    @{ Name='A1s'; File='C:\gitlab-repos\A1s_package\build\A1s.cfe' }
)) {
    foreach($step in @('load','update')) {
        $action = if($step -eq 'load') { @('/LoadCfg',$extension.File,'-Extension',$extension.Name) } else { @('/UpdateDBCfg','-Extension',$extension.Name) }
        $log = Join-Path $TargetInfoBase ($extension.Name+'-'+$step+'.log')
        $proc = Start-Process -FilePath $designer -ArgumentList (@('DESIGNER','/F',$TargetInfoBase)+$action+@('/Out',$log,'/DumpResult',($log+'.result'),'/DisableStartupMessages','/DisableStartupDialogs')) -WindowStyle Hidden -PassThru
        $proc.WaitForExit()
        if($proc.ExitCode -ne 0 -or (Get-Content -LiteralPath ($log+'.result') -Raw).Trim() -ne '0') { throw ('Extension installation failed: '+$log) }
    }
}
& 'C:\gitlab-repos\buh_migration\tools\set-project-extension-modes.ps1' -InfoBase $TargetInfoBase
function P($t,$n) { return ,$t.GetType().InvokeMember($n,[Reflection.BindingFlags]::GetProperty,$null,$t,$null) }
function S($t,$n,$v) { $t.GetType().InvokeMember($n,[Reflection.BindingFlags]::SetProperty,$null,$t,@($v)) | Out-Null }
function M($t,$n,[object[]]$a=@()) { return ,$t.GetType().InvokeMember($n,[Reflection.BindingFlags]::InvokeMethod,$null,$t,$a) }
$connector = New-Object -ComObject 'V85.COMConnector'
$source = $connector.Connect('File="' + $SourceInfoBase + '";')
$target = $connector.Connect('File="' + $TargetInfoBase + '";')
M $source 'BeginTransaction' | Out-Null
try {
    # Synthetic completed BSP state, only in the source transaction. No handlers are run.
    $md = P $source 'Metadata'
    $bsp = P $source 'ОбновлениеИнформационнойБазыСлужебный'
    M $bsp 'УстановитьВерсиюИБ' @((P $md 'Name'),(P $md 'Version'),$true,$true) | Out-Null
    $state = M $bsp 'СведенияОбОбновленииИнформационнойБазы'
    S $state 'ОтложенноеОбновлениеЗавершеноУспешно' $true
    S $state 'ЛегальнаяВерсия' (P $md 'Version')
    M (P (P $source 'Constants') 'СведенияОбОбновленииИБ') 'Set' @((M $source 'NewObject' @('ValueStorage',$state))) | Out-Null
    foreach ($name in @('ОтложенноеОбновлениеЗавершеноУспешно','ОтложенноеОбновлениеВГлавномУзлеЗавершеноУспешно')) {
        M (P (P $source 'Constants') $name) 'Set' @($true) | Out-Null
    }
    $user = M (P $target 'InfoBaseUsers') 'CreateUser'
    S $user 'Name' 'finalization-probe'
    S $user 'StandardAuthentication' $true
    foreach ($name in @('АдминистраторСистемы','ПолныеПрава','ИнтерактивноеОткрытиеВнешнихОтчетовИОбработок')) {
        M (P $user 'Roles') 'Add' @((M (P (P $target 'Metadata') 'Roles') 'Find' @($name))) | Out-Null
    }
    $protection = M $target 'NewObject' @('UnsafeOperationProtectionDescription')
    S $protection 'UnsafeOperationWarnings' $false
    S $user 'UnsafeOperationProtection' $protection
    M $user 'Write' | Out-Null
    $epf = M (P $target 'ExternalDataProcessors') 'Create' @([IO.Path]::GetFullPath($ExternalProcessor),$false,$protection)
    . (Join-Path $PSScriptRoot 'assert-migrator-version.ps1')
    Assert-MigratorVersion -Processor $epf
    $contexts = M $target 'NewObject' @('Structure')
    foreach ($phase in @('КонтрольСостава','ReferenceShells','Constants','ObjectData','Registers','Recalculations','RegisterTotals','Sequences','ExchangeRegistrations','NumberingState')) {
        $bad = $phase -eq 'NumberingState'
        M $contexts 'Insert' @($phase,(M $target 'NewObject' @('Structure','ЕстьОшибки,ПокрытиеФазыПолное',$bad,(-not $bad)))) | Out-Null
    }
    M $epf 'ВключитьВозвратЖурналовНаКлиент' | Out-Null
    M $epf 'УстановитьПринудительноеЗавершениеИнициализации' @($true) | Out-Null
    $logs = Join-Path $PSScriptRoot '..\reports\forced-finalization-startup-smoke'
    Write-Host 'Running actual finalization with a deliberately failed prior phase.'
    $result = M $epf 'ВыполнитьЗавершениеОтложеннойИнициализации' @($source,(M $epf 'СоздатьТаблицуСоответствий'),$contexts,[IO.Path]::GetFullPath($logs))
    $journal = P $result 'Журнал'
    $errors = @()
    for($i=0;$i -lt (M $journal 'Count');$i++) {
        $row = M $journal 'Get' @($i)
        if ((P $row 'Уровень') -eq 'Ошибка') { $errors += [ordered]@{message=(P $row 'Сообщение'); details=(P $row 'Подробности')} }
    }
    New-Item -ItemType Directory -Path $logs -Force | Out-Null
    $errors | ConvertTo-Json -Depth 5 | Set-Content -LiteralPath (Join-Path $logs 'finalization-errors.json') -Encoding utf8
    $errors | Select-Object -First 3 | ConvertTo-Json -Depth 5 | Write-Host
    if (-not (P $result 'ЕстьОшибки') -or (P $result 'ПокрытиеФазыПолное') -or -not (P $result 'ИнициализацияРазрешена')) { throw 'Finalization lost the prior failure or failed to enable working mode.' }
    if ((P $result 'ОшибокЗаписи') -ne 1) { throw ('Preparation failed in addition to the injected phase failure; inspect ' + $logs) }
    if (M (P $target 'ОбновлениеИнформационнойБазы') 'НеобходимоОбновлениеИнформационнойБазы') { throw 'BSP state was not prepared.' }
    $resultPath = 'C:\gitlab-repos\buh_migration\build\research-deferred-initialization\startup-probe-result.json'
    if (Test-Path -LiteralPath $resultPath) { Remove-Item -LiteralPath $resultPath }
    $args1c = @('ENTERPRISE','/F',('"'+$TargetInfoBase+'"'),'/N','finalization-probe','/Execute',('"'+$Probe+'"'),'/C','working-startup-probe','/Out',('"'+$logs+'\client.log"'),'/DisableStartupMessages','/DisableStartupDialogs')
    $client = Start-Process -FilePath $Platform -ArgumentList $args1c -WindowStyle Hidden -PassThru
    Write-Host ('Working client PID: '+$client.Id)
    $client.WaitForExit()
    if ($client.ExitCode -ne 0) { throw ('Working client did not exit cleanly: '+$client.ExitCode) }
    $clientLog = Get-Content -LiteralPath (Join-Path $logs 'client.log') -Raw
    if ($clientLog -match 'Серверные вызовы при завершении работы запрещены|Ошибка при вызове метода') { throw 'Client startup or shutdown logged an error.' }
    $startup = Get-Content -LiteralPath $resultPath -Raw | ConvertFrom-Json
    if (-not $startup.clientStarted -or $startup.startupDisabled -or $startup.bspUpdateRequired -or -not $startup.sourceUuidPolicy) { throw ('Working startup failed: '+($startup|ConvertTo-Json -Compress)) }
    [ordered]@{passed=$true; actualFinalization=$true; priorFailurePreserved=$true; bspStatePrepared=$true; workingClientRestarted=$true; clientExitedCleanly=$true; startup=$startup} | ConvertTo-Json -Depth 6
} finally {
    M $source 'RollbackTransaction' | Out-Null
}
