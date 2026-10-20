[CmdletBinding()]
param(
    [string]$InfoBase = 'C:\1c-dbs\.tmp-business-forms-20261001',
    [string]$User = 'UIFormsProbe',
    [string]$ExternalProcessor = (Join-Path $PSScriptRoot '..\build\research-deferred-initialization\COMМиграторДанных.epf'),
    [ValidateSet('', 'missing-role', 'ambiguous-role')][string]$Scenario = ''
)
$ErrorActionPreference = 'Stop'
if ((Split-Path -Leaf ([IO.Path]::GetFullPath($InfoBase))) -notlike '.tmp-*') { throw 'Isolated .tmp- database required.' }
function P($t,$n) { return ,$t.GetType().InvokeMember($n,[Reflection.BindingFlags]::GetProperty,$null,$t,$null) }
function M($t,$n,[object[]]$a=@()) { return ,$t.GetType().InvokeMember($n,[Reflection.BindingFlags]::InvokeMethod,$null,$t,$a) }
function S($t,$n,$v) { $t.GetType().InvokeMember($n,[Reflection.BindingFlags]::SetProperty,$null,$t,@($v)) | Out-Null }
$connector = New-Object -ComObject V85.COMConnector
$connection = $connector.Connect('File="'+[IO.Path]::GetFullPath($InfoBase)+'";Usr="'+$User+'";')
try {
    $protection = M $connection NewObject @('UnsafeOperationProtectionDescription')
    S $protection UnsafeOperationWarnings $false
    $processor = M (P $connection ExternalDataProcessors) Create @([IO.Path]::GetFullPath($ExternalProcessor),$false,$protection)
    $result = M $processor 'ВыполнитьСамопроверкуПерепривязкиРолей' @($Scenario)
    if (-not (P $result 'Выполнено') -or (P $result 'ЗаписейИБ') -ne 0) { throw 'Native profile role rebind test failed.' }
    if ($Scenario -and -not (P $result 'ОтказПодтвержден')) { throw 'Expected strict rejection was not verified.' }
    @{passed=$true;scenario=$Scenario;rolledBack=$true;base=(Split-Path -Leaf $InfoBase)} | ConvertTo-Json
} finally {
    if ($connection) { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($connection) }
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($connector)
}
