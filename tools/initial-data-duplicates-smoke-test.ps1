[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)][string]$InfoBase,
    [string]$ExternalProcessor = (Join-Path $PSScriptRoot '..\build\research-deferred-initialization\COMМиграторДанных.epf'),
    [string]$COMConnector = 'V85.COMConnector',
    [switch]$BeforeMigration,
    [switch]$Inventory,
    [switch]$SummaryOnly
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
# Catalog natural-key matching and its tests live in the initialized-target archive.
if (-not $BeforeMigration) { $Inventory = $true }
$method = if ($Inventory) { 'ПолучитьНепустыеТипыПриемника' } else { 'ПроверитьНачальныеОбъектыДоМиграции' }
$methodArguments = if ($Inventory) { @() } else { @($connection) }
$result = Invoke-COMMethod $processor $method $methodArguments
$journal = Get-COMProperty $result 'Журнал'
$count = Invoke-COMMethod $journal 'Count'
$errors = Get-COMProperty $result 'ОшибокЗаписи'
$events = for ($i=0; $i -lt $count -and (-not $SummaryOnly -or $errors -ne 0); $i++) {
    $row = Invoke-COMMethod $journal 'Get' @($i)
    $event = [ordered]@{}
    foreach ($field in @('Уровень','ОбъектМетаданных','Сообщение','Подробности')) {
        $event[$field] = Get-COMProperty $row $field
    }
    [pscustomobject]$event
}
$report = if ($Inventory) { '../build/initial-data-types-smoke.json' } elseif ($BeforeMigration) { '../build/initial-data-before-migration-smoke.json' } else { '../build/initial-data-duplicates-smoke.json' }
if (-not $SummaryOnly -or $errors -ne 0) {
    $events | ConvertTo-Json -Depth 5 | Set-Content (Join-Path $PSScriptRoot $report) -Encoding utf8
}
Write-Output "Events=$count; Errors=$errors; database writes=0"
$events | Where-Object Уровень -eq 'Ошибка' | Select-Object -First 5 | Format-List
if ($errors -ne 0) { throw 'Duplicate diagnostics failed.' }
if ($Inventory -and -not $SummaryOnly) {
    $types = @($events | Where-Object { $_.Сообщение -eq 'Непустой тип приемника.' })
    if ($types.Count -ne (Get-COMProperty $result 'НепустыхТипов')) { throw 'Inventory count mismatch.' }
    if (@($types.ОбъектМетаданных | Sort-Object -Unique).Count -ne $types.Count) { throw 'Duplicate type rows.' }
    foreach ($row in $types) {
        if ($row.Подробности -notmatch '^Количество=([1-9][0-9]*)$') { throw 'Empty or invalid count.' }
    }
    Write-Output "Nonempty types=$($types.Count); one row per type; no source argument."
}
