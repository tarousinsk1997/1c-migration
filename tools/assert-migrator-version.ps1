# Smoke-тест должен проверять собранный текущий master, а не одноимённую старую EPF.
function Assert-MigratorVersion {
    param([Parameter(Mandatory = $true)]$Processor)
    $modulePath = Join-Path $PSScriptRoot '..\src\COMМиграторДанных\Ext\ObjectModule.bsl'
    $source = Get-Content -LiteralPath $modulePath -Raw -Encoding UTF8
    $match = [regex]::Match($source, '(?s)Функция ВерсияМигратора\(\) Экспорт.*?Возврат "([^"\r\n]+)";')
    if (-not $match.Success) { throw 'Cannot read source migrator version.' }
    $actual = $Processor.GetType().InvokeMember('ВерсияМигратора', [Reflection.BindingFlags]::InvokeMethod, $null, $Processor, @())
    if ([string]$actual -ne $match.Groups[1].Value) {
        throw "Loaded EPF version $actual differs from source $($match.Groups[1].Value). Rebuild or specify the current ExternalProcessor."
    }
}
