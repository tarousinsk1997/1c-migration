[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$InfoBase,

    [Parameter(Mandatory = $true)]
    [string]$ExternalProcessor,

    [string]$COMConnector = 'V85.COMConnector'
)

$ErrorActionPreference = 'Stop'

function Invoke-COMMethod {
    param($Target, [string]$Name, [object[]]$Arguments = @())
    $result = $Target.GetType().InvokeMember(
        $Name,
        [System.Reflection.BindingFlags]::InvokeMethod,
        $null,
        $Target,
        $Arguments)
    return ,$result
}

function Get-COMProperty {
    param($Target, [string]$Name)
    $result = $Target.GetType().InvokeMember(
        $Name,
        [System.Reflection.BindingFlags]::GetProperty,
        $null,
        $Target,
        $null)
    return ,$result
}

function Set-COMProperty {
    param($Target, [string]$Name, $Value)
    $Target.GetType().InvokeMember(
        $Name,
        [System.Reflection.BindingFlags]::SetProperty,
        $null,
        $Target,
        @($Value)) | Out-Null
}

if (-not (Test-Path -LiteralPath $ExternalProcessor -PathType Leaf)) {
    throw "EPF для smoke-теста не найден: $ExternalProcessor"
}

$connectionString = if ($InfoBase -match '^\s*File\s*=') {
    $InfoBase
} else {
    'File="' + $InfoBase.Replace('"', '""') + '";'
}

$connector = New-Object -ComObject $COMConnector
$connection = $connector.Connect($connectionString)

$protection = Invoke-COMMethod $connection 'NewObject' @('UnsafeOperationProtectionDescription')
Set-COMProperty $protection 'UnsafeOperationWarnings' $false

$externalProcessors = Get-COMProperty $connection 'ExternalDataProcessors'
$processor = Invoke-COMMethod $externalProcessors 'Create' @($ExternalProcessor, $false, $protection)

$mapping = Invoke-COMMethod $processor 'СоздатьТаблицуСоответствий'
$analysis = Invoke-COMMethod $processor 'СоздатьТаблицуРезультатаАнализа'
$journal = Invoke-COMMethod $processor 'СоздатьТаблицуЖурнала'

$mappingColumns = Get-COMProperty $mapping 'Columns'
$analysisColumns = Get-COMProperty $analysis 'Columns'
$journalColumns = Get-COMProperty $journal 'Columns'

$result = [pscustomobject]@{
    MappingColumns = Invoke-COMMethod $mappingColumns 'Count'
    AnalysisColumns = Invoke-COMMethod $analysisColumns 'Count'
    JournalColumns = Invoke-COMMethod $journalColumns 'Count'
}

if ($result.MappingColumns -ne 3 -or $result.AnalysisColumns -ne 7 -or $result.JournalColumns -ne 7) {
    throw "Runtime-smoke test вернул неожиданную структуру: $($result | ConvertTo-Json -Compress)"
}

Write-Output "Runtime-smoke test пройден: $($result | ConvertTo-Json -Compress)"
