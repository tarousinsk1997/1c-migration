[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)][string]$InfoBase,
    [string]$ExternalProcessor = (Join-Path $PSScriptRoot '..\build\COMМиграторДанных.epf'),
    [string]$COMConnector = 'V85.COMConnector'
)

# Read-only metadata queries and validation of the deletion candidate name format.
# Does not call cleanup, restore predefined data, or delete/write any database objects.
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
$result = Invoke-COMMethod $processor 'ВыполнитьСамопроверкуПоискаСлужебныхПредопределенных'
$summary = [ordered]@{}
foreach ($field in @('Выполнено', 'ФорматПроверен', 'Справочников', 'Кандидатов', 'ЗаписейИБ')) {
    $summary[$field] = Get-COMProperty $result $field
}
if (-not $summary['Выполнено'] -or $summary['ЗаписейИБ'] -ne 0) {
    throw 'Проверка поиска служебных предопределенных не завершена успешно.'
}
$summary | ConvertTo-Json -Compress
