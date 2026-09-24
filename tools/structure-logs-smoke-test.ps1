[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)][string]$InfoBase,
    [string]$ExternalProcessor = (Join-Path $PSScriptRoot '..\build\research-deferred-initialization\COMМиграторДанных.epf'),
    [string]$COMConnector = 'V85.COMConnector'
)

# The BSL self-test creates only in-memory values and synthetic references.
# It neither writes catalog objects nor starts migration phases.
$ErrorActionPreference = 'Stop'
function Invoke-COMMethod($Target, [string]$Name, [object[]]$Arguments = @()) {
    return ,$Target.GetType().InvokeMember($Name, [Reflection.BindingFlags]::InvokeMethod,
        $null, $Target, $Arguments)
}
function Get-COMProperty($Target, [string]$Name) {
    return ,$Target.GetType().InvokeMember($Name, [Reflection.BindingFlags]::GetProperty,
        $null, $Target, $null)
}
$connector = New-Object -ComObject $COMConnector
$connection = $connector.Connect('File="' + $InfoBase.Replace('"', '""') + '";')
$protection = Invoke-COMMethod $connection 'NewObject' @('UnsafeOperationProtectionDescription')
$protection.GetType().InvokeMember('UnsafeOperationWarnings', [Reflection.BindingFlags]::SetProperty,
    $null, $protection, @($false)) | Out-Null
$manager = Get-COMProperty $connection 'ExternalDataProcessors'
$processor = Invoke-COMMethod $manager 'Create' @([IO.Path]::GetFullPath($ExternalProcessor), $false, $protection)
. (Join-Path $PSScriptRoot 'assert-migrator-version.ps1')
Assert-MigratorVersion -Processor $processor
$logDirectory = Join-Path $PSScriptRoot ('..\build\structure-log-smoke-' + [Guid]::NewGuid().ToString('N'))
$logDirectory = [IO.Path]::GetFullPath($logDirectory)
$result = Invoke-COMMethod $processor 'ВыполнитьСамопроверкуСтруктурныхЖурналов' @($logDirectory)
$summary = [ordered]@{}
foreach ($field in @('Выполнено', 'СтруктурныхФайлов', 'БезДублей', 'Анонимизация', 'ЗаписейИБ')) {
    $summary[$field] = Get-COMProperty $result $field
}
if (-not $summary['Выполнено'] -or $summary['ЗаписейИБ'] -ne 0) {
    throw 'Проверка структурных журналов не завершена успешно.'
}
$events = @()
foreach ($file in Get-ChildItem -LiteralPath $logDirectory -Filter '*.jsonl') {
    $raw = [IO.File]::ReadAllText($file.FullName)
    if ($raw.Contains('structure-test-secret')) { throw 'Secret leaked into live logs' }
    foreach ($line in Get-Content -LiteralPath $file.FullName) {
        $row = $line | ConvertFrom-Json
        if ($row.type -eq 'event') {
            $expectedPrefix = switch ($row.phase) {
                'ReferenceStructureMismatch' { 'reference-structure-mismatches-' }
                'RegisterStructureMismatch' { 'register-structure-mismatches-' }
                default { throw 'Unexpected live event phase' }
            }
            if (-not $file.Name.StartsWith($expectedPrefix)) { throw 'Event duplicated in a general file' }
            $events += $row
        }
    }
}
if ($events.Count -ne 2 -or @($events.phase | Sort-Object -Unique).Count -ne 2) {
    throw 'Live structural events missing or duplicated'
}
$summary['КаталогПроверки'] = $logDirectory
$summary | ConvertTo-Json -Compress
