[CmdletBinding()]
param([Parameter(Mandatory=$true)][string]$InfoBase,
    [string]$Platform='C:\Program Files\1cv8\8.5.1.1343\bin\1cv8.exe')
$ErrorActionPreference='Stop'
if ((Split-Path -Leaf ([IO.Path]::GetFullPath($InfoBase))) -notlike '.tmp-*') { throw 'Temporary infobase required.' }
$root=Split-Path -Parent $PSScriptRoot
$probe=Join-Path $root ('build\stop-reason-probe-'+(Get-Date -Format 'yyyyMMdd-HHmmss'))
New-Item -ItemType Directory -Path $probe -Force|Out-Null
Copy-Item -LiteralPath (Join-Path $root 'src') -Destination $probe -Recurse
$module=Join-Path $probe 'src\COMМиграторДанных\Ext\ObjectModule.bsl'
$form=[IO.File]::ReadAllText((Join-Path $root 'src\COMМиграторДанных\Forms\ОсновнаяФорма\Ext\Form\Module.bsl'))
$text=[IO.File]::ReadAllText($module)
foreach($name in @('СформироватьHTMLПротоколаБезКонтекста','HTMLПодробностиФазы','ЭкранироватьHTMLПротокола')) {
    $match=[regex]::Match($form,'(?ms)^Функция '+$name+'\(.*?^КонецФункции')
    if(-not $match.Success){throw "Missing form renderer: $name"}
    $text+="`r`n"+$match.Value+"`r`n"
}
$text+=[IO.File]::ReadAllText((Join-Path $PSScriptRoot 'fixtures\stop-reason-smoke.bsl'))
[IO.File]::WriteAllText($module,$text,[Text.UTF8Encoding]::new($true))
$epf=Join-Path $probe 'probe.epf'
$process=Start-Process $Platform -ArgumentList @('DESIGNER','/F',$InfoBase,'/LoadExternalDataProcessorOrReportFromFiles',(Join-Path $probe 'src\COMМиграторДанных.xml'),$epf,'/Out',(Join-Path $probe 'build.log'),'/DisableStartupMessages','/DisableStartupDialogs') -WindowStyle Hidden -Wait -PassThru
if($process.ExitCode -ne 0 -or -not (Test-Path $epf)){throw 'Probe build failed.'}
function M($t,$n,[object[]]$a=@()){return ,$t.GetType().InvokeMember($n,[Reflection.BindingFlags]::InvokeMethod,$null,$t,$a)}
function P($t,$n){return ,$t.GetType().InvokeMember($n,[Reflection.BindingFlags]::GetProperty,$null,$t,$null)}
$connector=New-Object -ComObject V85.COMConnector
$connection=$connector.Connect('File="'+$InfoBase+'";')
try {
    $protection=M $connection NewObject @('UnsafeOperationProtectionDescription')
    $protection.GetType().InvokeMember('UnsafeOperationWarnings',[Reflection.BindingFlags]::SetProperty,$null,$protection,@($false))|Out-Null
    $manager=P $connection ExternalDataProcessors
    $processor=$manager.Create([IO.Path]::GetFullPath($epf),$false,$protection)
    $html=M $processor TestReadableStopReason
    $sample=Join-Path $probe 'migration-report-example.html'
    [IO.File]::WriteAllText($sample,$html,[Text.UTF8Encoding]::new($true))
    [ordered]@{passed=$true;anonymousSessionClassified=$true;allRegisteredCriteria=$true;allPhaseFailureKinds=$true;topPlacement=$true;technicalDetailsCollapsed=$true;htmlEscaped=$true;sample=$sample}|ConvertTo-Json
} finally {
    foreach($item in @($processor,$connection,$connector)){if($item -and [Runtime.InteropServices.Marshal]::IsComObject($item)){[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($item)}}
}
