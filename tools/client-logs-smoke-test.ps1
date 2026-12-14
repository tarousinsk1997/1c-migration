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
Invoke-COMMethod $processor 'УстановитьОбходСодержимогоХранилищ' @($true) | Out-Null
$result = Invoke-COMMethod $processor 'ВыполнитьСамопроверкуКлиентскихЖурналов'
$packet = (Get-COMProperty $result 'ПакетJSON') | ConvertFrom-Json
if (-not $packet.ОшибкаСерверногоВызова) { throw 'Exception packet marker missing' }
$events = @()
$checkpoint = @()
foreach ($file in $packet.Файлы) {
    if ($file.ИмяФайла -match '[\\/:]' -or $file.ИмяФайла.Contains('..')) {
        throw 'Server returned an absolute or unsafe filename'
    }
    foreach ($line in $file.Строки) {
        if ([string]::IsNullOrWhiteSpace($line)) { continue }
        $row = $line | ConvertFrom-Json
        if ($row.type -eq 'event' -and -not $row.PSObject.Properties['occurrences']) { $events += $row }
        if ($row.type -eq 'phase_completed') { $checkpoint += $row }
    }
}
# Six synthetic events plus the storage policy recorded when the log opens.
if ($events.Count -ne 7 -or $checkpoint.Count -ne 2) {
    throw 'Incomplete exception packet or checkpoint'
}
[ordered]@{
    Выполнено = Get-COMProperty $result 'Выполнено'
    Событий = $events.Count
    Файлов = $packet.Файлы.Count
    Checkpoint = $checkpoint.Count
    ЗаписейИБ = Get-COMProperty $result 'ЗаписейИБ'
} | ConvertTo-Json -Compress
