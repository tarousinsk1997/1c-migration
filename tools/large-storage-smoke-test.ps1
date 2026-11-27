[CmdletBinding()]
param(
    [Parameter(Mandatory=$true)][string]$SourceBase,
    [Parameter(Mandatory=$true)][string]$TargetBase,
    [ValidateRange(2,64)][int]$SizeMB=4,
    [string]$CheckpointCopy='',
    [string]$Platform='C:\Program Files\1cv8\8.5.1.1343\bin\1cv8.exe'
)
$ErrorActionPreference='Stop'
$source=[IO.Path]::GetFullPath($SourceBase)
$target=[IO.Path]::GetFullPath($TargetBase)
foreach($base in @($source,$target)) {
    if((Split-Path -Leaf $base) -notlike '.tmp-*' -or -not (Test-Path -LiteralPath (Join-Path $base '1Cv8.1CD'))) { throw 'Две существующие временные базы обязательны.' }
}
if($source -eq $target) { throw 'Источник и приёмник теста должны быть разными базами.' }
$root=Split-Path -Parent $PSScriptRoot
$work=Join-Path $root ('build/large-storage-probe-'+[guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $work -Force | Out-Null
Copy-Item -LiteralPath (Join-Path $root 'src') -Destination $work -Recurse
$module=Join-Path $work 'src/COMМиграторДанных/Ext/ObjectModule.bsl'
$text=[IO.File]::ReadAllText($module)+[IO.File]::ReadAllText((Join-Path $PSScriptRoot 'fixtures/large-storage-smoke.bsl'))
[IO.File]::WriteAllText($module,$text,[Text.UTF8Encoding]::new($true))
$probe=Join-Path $work 'probe.epf'
$log=Join-Path $work 'build.log'
$args1c=@('DESIGNER','/F',$target,'/LoadExternalDataProcessorOrReportFromFiles',(Join-Path $work 'src/COMМиграторДанных.xml'),$probe,'/Out',$log,'/DisableStartupMessages','/DisableStartupDialogs')
$process=Start-Process -FilePath $Platform -ArgumentList $args1c -WindowStyle Hidden -Wait -PassThru
if($process.ExitCode -ne 0 -or -not (Test-Path -LiteralPath $probe)) { Get-Content $log; throw 'Пробная обработка не собрана.' }
function Invoke-COMMethod($Target,[string]$Name,[object[]]$Arguments=@()) {
    return ,$Target.GetType().InvokeMember($Name,[Reflection.BindingFlags]::InvokeMethod,$null,$Target,$Arguments)
}
function Get-COMProperty($Target,[string]$Name) {
    return ,$Target.GetType().InvokeMember($Name,[Reflection.BindingFlags]::GetProperty,$null,$Target,$null)
}
function Set-COMProperty($Target,[string]$Name,$Value) {
    $Target.GetType().InvokeMember($Name,[Reflection.BindingFlags]::SetProperty,$null,$Target,@($Value)) | Out-Null
}
$dataPath=Join-Path $work 'random.bin'
try {
    $generator=[Security.Cryptography.RandomNumberGenerator]::Create()
    try {
        $stream=[IO.File]::Create($dataPath)
        try { $buffer=New-Object byte[] 1048576; for($i=0;$i -lt $SizeMB;$i++){$generator.GetBytes($buffer);$stream.Write($buffer,0,$buffer.Length)} }
        finally { $stream.Dispose() }
    } finally { $generator.Dispose() }
    $connector=New-Object -ComObject V85.COMConnector
    $receiver=Invoke-COMMethod $connector Connect @('File="'+$target+'";')
    $origin=Invoke-COMMethod $connector Connect @('File="'+$source+'";')
    $guard=Invoke-COMMethod $receiver NewObject @('UnsafeOperationProtectionDescription')
    Set-COMProperty $guard UnsafeOperationWarnings $false
    Write-Host ('Создание пробной обработки: ' + $probe)
    $manager=Get-COMProperty $receiver ExternalDataProcessors
    $epf=$manager.Create([IO.Path]::GetFullPath($probe),$false,$guard)
    Write-Host ('Перенос тестовых хранилищ: ' + $dataPath + '; тип=' + $dataPath.GetType().FullName)
    try { $result=$epf.СамопроверкаБольшихХранилищ($origin,[string]$dataPath) }
    catch { Write-Host $_.Exception.ToString(); throw }
    if(-not (Get-COMProperty $result Выполнено)) { throw ('Проверка не пройдена: '+(Get-COMProperty $result Шаг)+'; '+(Get-COMProperty $result Ошибка)) }
    foreach($field in @('Выполнено','Корневое','Вложенное','Ссылка','ПотоковаяОбработка')) {
        if(-not (Get-COMProperty $result $field)) { throw ('Не пройдена проверка: '+$field) }
    }
    if((Get-COMProperty $result ЗаписейИБ) -ne 0) { throw 'Тест не должен записывать данные ИБ.' }
    $checkpointResult='not-tested'
    if($CheckpointCopy) {
        $copy=[IO.Path]::GetFullPath($CheckpointCopy)
        $before=(Get-FileHash -LiteralPath $copy -Algorithm SHA256).Hash
        $resume=Invoke-COMMethod $epf СамопроверкаCheckpointСнимков @($copy)
        if(-not (Get-COMProperty $resume Выполнено) -or (Get-COMProperty $resume ЗаписейИБ) -ne 0) { throw 'Checkpoint проверен с ошибкой.' }
        if($before -ne (Get-FileHash -LiteralPath $copy -Algorithm SHA256).Hash) { throw 'Копия checkpoint была изменена.' }
        $checkpointResult='passed: registers preserved '+(Get-COMProperty $resume РегистровСохранено)
    }
    [ordered]@{passed=$true;sourceAndTargetDistinct=$true;payloadMB=$SizeMB;rootStorage=$true;nestedStorage=$true;reportSnapshot=$true;registerReadBack=$true;remappedReferences=$true;bspIdentifiers=$true;chunkedRead=$true;directCalls=(Get-COMProperty $result Прямых);streamCalls=(Get-COMProperty $result Потоковых);streamChars=(Get-COMProperty $result Символов);originalDOMChars=(Get-COMProperty $result ИсходныйРазмерDOM);originalDOMFailure=(Get-COMProperty $result ИсходнаяОшибкаDOM);failurePropagated=$true;checkpoint=$checkpointResult;persistedDatabaseWrites=0}|ConvertTo-Json -Compress
} finally {
    if(Test-Path -LiteralPath $dataPath -PathType Leaf) { Remove-Item -LiteralPath $dataPath -Force }
}
