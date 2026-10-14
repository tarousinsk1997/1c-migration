[CmdletBinding()]
param(
    [Parameter(Mandatory=$true)][string]$InfoBase,
    [string]$User = '',
    [string]$SourceInfoBase = '',
    [switch]$NewsOnly,
    [string]$Processor = (Join-Path $PSScriptRoot '..\build\COMМиграторДанных.epf'),
    [switch]$BuildFullMap,
    [switch]$Inventory,
    [switch]$RegisterKeysOnly,
    [switch]$CheckKeysOnly,
    [switch]$Completion,
    [switch]$PrepareMetadata,
    [switch]$NoInitRegression
)
$ErrorActionPreference = 'Stop'
$testPath = [IO.Path]::GetFullPath($InfoBase)
if ((Split-Path -Leaf $testPath) -notlike '.tmp-dual-init-*') {
    throw 'Use a disposable .tmp-dual-init-* database.'
}
function P($target, $name) {
    return ,$target.GetType().InvokeMember($name, [Reflection.BindingFlags]::GetProperty, $null, $target, $null)
}
function M($target, $name, [object[]]$arguments = @()) {
    return ,$target.GetType().InvokeMember($name, [Reflection.BindingFlags]::InvokeMethod, $null, $target, $arguments)
}
$connector = New-Object -ComObject V85.COMConnector
$connection = $connector.Connect('File="' + $testPath + '";Usr="' + $User + '";')
if ([string]::IsNullOrEmpty($SourceInfoBase)) { $SourceInfoBase = $testPath }
if ((Split-Path -Leaf $SourceInfoBase) -notlike '.tmp-dual-init-*') { throw 'Disposable source required.' }
$source = $connector.Connect('File="' + $SourceInfoBase + '";Usr="' + $User + '";')
$protection = M $connection NewObject @('UnsafeOperationProtectionDescription')
$null = $protection.GetType().InvokeMember('UnsafeOperationWarnings', [Reflection.BindingFlags]::SetProperty, $null, $protection, @($false))
$processorObject = M (P $connection ExternalDataProcessors) Create @([IO.Path]::GetFullPath($Processor), $false, $protection)
if ($NewsOnly) { M $processorObject ПроверитьДополнительныеНовостиТестовогоПриемника @($source); return }
if ($CheckKeysOnly) {
    $check = M $processorObject ВыполнитьСамопроверкуКлючейИнициализированнойСверки @($source)
    if (-not (P $check Выполнено)) { throw 'Checkpoint key round-trip failed.' }
    @{passed=$true;rows=(P $check Строк);emptyKeys=(P $check ПустыхКлючей);writes=(P $check ЗаписейИБ)} | ConvertTo-Json -Compress
    return
}
if ($PrepareMetadata) { M $processorObject ПодготовитьИдентификаторыТестовогоПриемника @($source) }
if ($NoInitRegression) {
    if (-not (M $processorObject НачальнаяИнициализацияОтложена)) { throw 'No-init stand required.' }
    foreach ($method in @('ВыполнитьСамопроверкуИсходныхUUID','ВыполнитьСамопроверкуРежимовХранилища','ВыполнитьСамопроверкуДействийЗавершения')) {
        $check = M $processorObject $method @($source)
        if (-not (P $check Выполнено)) { throw "No-init regression failed: $method" }
        Write-Output "$method : passed"
    }
    return
}
if ($RegisterKeysOnly) {
    M $processorObject ВыполнитьСамопроверкуТиповКлючейНачальныхРегистров
    return
}
M $processorObject ВыполнитьСамопроверкуФиксированнойКарты
M $processorObject ВыполнитьСамопроверкуСохраненнойДедупликации @($source)
M $processorObject ВыполнитьСамопроверкуСпециализированныхКарт @($source)
M $processorObject ВыполнитьСамопроверкуПравилИнициализированногоПриемника
M $processorObject ВыполнитьСамопроверкуТипизированногоНачальногоКлюча
if ($BuildFullMap -or $Completion) {
    M $processorObject ВыполнитьСамопроверкуПостроенияФиксированнойКарты @($source, ('File="' + $testPath + '";'), [bool]$Completion)
}
if ($Inventory) { M $processorObject ВыполнитьСамопроверкуНачальногоСостава }
