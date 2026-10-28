[CmdletBinding()]
param([Parameter(Mandatory=$true)][string]$InfoBase, [string]$Platform='C:\Program Files\1cv8\8.5.1.1343\bin\1cv8.exe', [switch]$SkipBuild, [switch]$PolicyOnly)
$ErrorActionPreference='Stop'
$root=Split-Path -Parent $PSScriptRoot
$probe=Join-Path $root 'build\account-predefined-probe'
New-Item -ItemType Directory -Path $probe -Force | Out-Null
Copy-Item -LiteralPath (Join-Path $root 'src') -Destination $probe -Recurse -Force
$module=Join-Path $probe 'src\COMМиграторДанных\Ext\ObjectModule.bsl'
$text=[IO.File]::ReadAllText($module)+[IO.File]::ReadAllText((Join-Path $PSScriptRoot 'fixtures\account-predefined-smoke.bsl'))+[IO.File]::ReadAllText((Join-Path $PSScriptRoot 'fixtures\post-repair-regressions.bsl'))
[IO.File]::WriteAllText($module,$text,[Text.UTF8Encoding]::new($true))
$epf=Join-Path $probe 'probe.epf'
$log=Join-Path $probe 'build.log'
$base=[IO.Path]::GetFullPath($InfoBase)
if((Split-Path -Leaf $base) -notlike '.tmp-*'){throw 'Isolated temporary database required.'}
$dbFile=Join-Path $base '1Cv8.1CD'
if(-not (Test-Path -LiteralPath $dbFile) -or (Get-Item -LiteralPath $dbFile).Length -lt 20MB){throw 'Prepared BP test database with extensions is required; refusing an absent or empty database.'}
$args1c=@('DESIGNER','/F',$base,'/LoadExternalDataProcessorOrReportFromFiles',(Join-Path $probe 'src\COMМиграторДанных.xml'),$epf,'/Out',$log,'/DisableStartupMessages','/DisableStartupDialogs')
if (-not $SkipBuild) {
$process=Start-Process $Platform -ArgumentList $args1c -WindowStyle Hidden -Wait -PassThru
if($process.ExitCode -ne 0 -or -not (Test-Path -LiteralPath $epf)){throw 'Native probe build failed'}
}
function P($t,$n){return ,$t.GetType().InvokeMember($n,[Reflection.BindingFlags]::GetProperty,$null,$t,$null)}
function M($t,$n,[object[]]$a=@()){return ,$t.GetType().InvokeMember($n,[Reflection.BindingFlags]::InvokeMethod,$null,$t,$a)}
function S($t,$n,$v){$t.GetType().InvokeMember($n,[Reflection.BindingFlags]::SetProperty,$null,$t,@($v))|Out-Null}
$connector=New-Object -ComObject V85.COMConnector
$target=$null
try {

 $target=$connector.Connect('File="'+$base+'";')
 $protection=M $target NewObject @('UnsafeOperationProtectionDescription')
 S $protection UnsafeOperationWarnings $false
 $manager=P $target ExternalDataProcessors
 $processor=$manager.Create([IO.Path]::GetFullPath($epf),$false,$protection)
 M $processor TestAccountPredefinedPolicy @($target)
 if (-not $PolicyOnly) {
 M $processor TestPostRepairXDTO @($target)
 M $processor TestPostRepairRegressions @($target)
 }
} catch {
 Write-Output $_.ScriptStackTrace
 throw
} finally {
 foreach($item in @($target,$connector)){if($item){[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($item)}}
}
