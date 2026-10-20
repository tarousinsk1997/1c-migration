[CmdletBinding()]
param(
 [string]$Platform='C:\Program Files\1cv8\8.5.1.1343\bin\1cv8.exe',
 [switch]$BuildOnly
)
$ErrorActionPreference='Stop'
$root=Split-Path -Parent $PSScriptRoot
$probe=Join-Path $root 'build\repair-journal-probe'
New-Item -ItemType Directory -Path $probe -Force | Out-Null
Copy-Item -LiteralPath (Join-Path $root 'src') -Destination $probe -Recurse -Force
$module=Join-Path $probe 'src\COMМиграторДанных\Ext\ObjectModule.bsl'
$text=[IO.File]::ReadAllText($module)
$text=$text.Replace('Перем ЖурналЗаданийВосстановления;',"Перем ЖурналЗаданийВосстановления;`r`nПерем ТестовыйИсточник;")
$start=$text.IndexOf('Функция ВосстановитьПоЖурналуРасхождений(')
$end=$text.IndexOf('КонецФункции',$start)
if($start -lt 0 -or $end -lt 0){throw 'Restore function not found'}
$fn=$text.Substring($start,$end-$start)
$call='Источник = ОткрытьИсточникДляДиагностики(СтрокаСоединения, Пользователь, Пароль, ИмяCOMСоединителя);'
if(-not $fn.Contains($call)){throw 'Source injection point changed'}
$fn=$fn.Replace($call,'Если ТестовыйИсточник <> Неопределено Тогда Источник = ТестовыйИсточник; Иначе '+$call+' КонецЕсли;')
$text=$text.Substring(0,$start)+$fn+$text.Substring($end)
$text += [IO.File]::ReadAllText((Join-Path $PSScriptRoot 'fixtures\repair-journal-smoke.bsl'))
[IO.File]::WriteAllText($module,$text,[Text.UTF8Encoding]::new($true))
$epf=Join-Path $probe 'probe.epf'
$log=Join-Path $probe 'build.log'
$args1c=@('DESIGNER','/F','C:\1c-dbs\.tmp-deferred-init-history-source-20260929','/LoadExternalDataProcessorOrReportFromFiles',(Join-Path $probe 'src\COMМиграторДанных.xml'),$epf,'/Out',$log,'/DisableStartupMessages','/DisableStartupDialogs')
$process=Start-Process $Platform -ArgumentList $args1c -WindowStyle Hidden -Wait -PassThru
if($process.ExitCode -ne 0 -or -not (Test-Path -LiteralPath $epf)){throw 'Native test probe build failed'}
if(-not $BuildOnly){
 foreach($driver in @('repair-journal-reference-smoke-test.ps1','repair-journal-ledger-smoke-test.ps1','repair-journal-register-smoke-test.ps1')){
  & powershell -NoProfile -File (Join-Path $PSScriptRoot $driver)
  if($LASTEXITCODE -ne 0){throw "Native repair journal scenario failed: $driver"}
 }
}
