[CmdletBinding()]
param(
    [string]$InfoBase = 'C:\1c-dbs\.tmp-business-forms-20261001',
    [string]$User = 'UIFormsProbe',
    [string]$Platform = 'C:\Program Files\1cv8\8.5.1.1343\bin\1cv8.exe'
)
$ErrorActionPreference = 'Stop'
if ((Split-Path -Leaf ([IO.Path]::GetFullPath($InfoBase))) -notlike '.tmp-*') { throw 'Isolated .tmp- database required.' }
$run = Join-Path $PSScriptRoot ('..\build\metadata-identifier-native-' + (Get-Date -Format 'yyyyMMdd-HHmmss'))
New-Item -ItemType Directory -Path $run -Force | Out-Null
$run = [IO.Path]::GetFullPath($run)
$probe = Join-Path $run 'MetadataIdentifierProbe.epf'
$metadata = Join-Path $PSScriptRoot 'fixtures\metadata-identifier-probe\src\MetadataIdentifierProbe.xml'
$arguments = @('DESIGNER','/F',('"'+$InfoBase+'"'),'/N',$User,'/LoadExternalDataProcessorOrReportFromFiles',('"'+$metadata+'"'),('"'+$probe+'"'),'/Out',('"'+$run+'\build.log"'),'/DumpResult',('"'+$run+'\build.result"'),'/DisableStartupMessages','/DisableStartupDialogs')
$builder = Start-Process -FilePath $Platform -ArgumentList $arguments -WindowStyle Hidden -PassThru
if (-not $builder.WaitForExit(60000)) { throw "Probe build timed out; PID $($builder.Id)" }
if ($builder.ExitCode -ne 0 -or (Get-Content -LiteralPath (Join-Path $run 'build.result') -Raw).Trim() -ne '0') { throw "Probe build failed: $run" }
function P($t,$n) { return ,$t.GetType().InvokeMember($n,[Reflection.BindingFlags]::GetProperty,$null,$t,$null) }
function M($t,$n,[object[]]$a=@()) { return ,$t.GetType().InvokeMember($n,[Reflection.BindingFlags]::InvokeMethod,$null,$t,$a) }
$connector = New-Object -ComObject V85.COMConnector
$connection = $connector.Connect('File="'+$InfoBase+'";Usr="'+$User+'";')
M $connection SetPrivilegedMode @($true) | Out-Null
$constant = P (P $connection Constants) 'IT_РазрешитьНачальнуюИнициализацию'
$oldValue = M $constant Get
$client = $null
try {
    M $constant Set @($false) | Out-Null
    $migrator = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '..\build\research-deferred-initialization\COMМиграторДанных.epf'))
    $resultPath = Join-Path $run 'result.json'
    $arguments = @('ENTERPRISE','/F',('"'+$InfoBase+'"'),'/N',$User,'/Execute',('"'+$probe+'"'),'/C',('"'+$migrator+'|'+$resultPath+'"'),'/Out',('"'+$run+'\client.log"'),'/DisableStartupMessages','/DisableStartupDialogs')
    $clientPlatform = Join-Path (Split-Path -Parent $Platform) "1cv8c.exe"
    $client = Start-Process -FilePath $clientPlatform -ArgumentList $arguments -WindowStyle Hidden -PassThru
    Write-Output "Native BSP test: PID $($client.Id); $run"
    $deadline = (Get-Date).AddMinutes(5)
    while (-not $client.HasExited -and (Get-Date) -lt $deadline) {
        if ($client.WaitForExit(10000)) { break }
        Write-Output 'Waiting for native BSP background preparation.'
    }
    if (-not $client.HasExited) { Stop-Process -Id $client.Id -Force; throw "Own test client timed out: $run" }
    if (-not (Test-Path -LiteralPath $resultPath)) { throw "No native BSP result: $run" }
    $result = Get-Content -LiteralPath $resultPath -Raw | ConvertFrom-Json
    $result | ConvertTo-Json -Depth 5
    if (-not $result.Выполнено) { throw "Native BSP test failed: $run" }
} finally {
    M $constant Set @($oldValue) | Out-Null
    foreach ($comObject in @($connection,$connector)) { if ($comObject) { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($comObject) } }
}
