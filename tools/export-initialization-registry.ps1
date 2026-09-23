[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)][string]$InfoBase,
    [Parameter(Mandatory = $true)][string]$OutputPath,
    [string]$COMConnector = 'V85.COMConnector'
)

# Получение описаний обработчиков. Само начальное заполнение и обновление не вызываются.
# Подключение запускает обычные обработчики сеанса БСП: применять к отдельной тестовой ИБ.
$ErrorActionPreference = 'Stop'
function Invoke-Method($Target, [string]$Name, [object[]]$Arguments = @()) {
    return ,$Target.GetType().InvokeMember($Name, [Reflection.BindingFlags]::InvokeMethod,
        $null, $Target, $Arguments)
}
function Get-Property($Target, [string]$Name) {
    return ,$Target.GetType().InvokeMember($Name, [Reflection.BindingFlags]::GetProperty,
        $null, $Target, $null)
}
function Add-SelectedHandlers($TreeRows, [string]$Subsystem, [string]$Mode, $Destination) {
    for ($i = 0; $i -lt (Invoke-Method $TreeRows 'Count'); $i++) {
        $row = Invoke-Method $TreeRows 'Get' @($i)
        $children = Get-Property $row 'Rows'
        if ((Invoke-Method $children 'Count') -gt 0) {
            Add-SelectedHandlers $children $Subsystem $Mode $Destination
        } else {
            $procedure = [string](Get-Property $row 'Процедура')
            if ([string]::IsNullOrWhiteSpace($procedure)) {
                throw "Empty procedure in selected leaf: $Subsystem / $Mode"
            }
            $Destination.Add([ordered]@{subsystem=$Subsystem; selectionMode=$Mode;
                procedure=$procedure; registrationVersion=Get-Property $row 'ВерсияРегистрации';
                groupVersion=Get-Property $row 'Версия'})
        }
    }
}
$connector = New-Object -ComObject $COMConnector
$connection = $connector.Connect('File="' + $InfoBase.Replace('"', '""') + '";')
$module = Get-Property $connection 'ОбновлениеИнформационнойБазыСлужебный'
$iterations = Invoke-Method $module 'ИтерацииОбновления'
$rows = [Collections.Generic.List[object]]::new()
$subsystems = [Collections.Generic.List[object]]::new()
$selected = [Collections.Generic.List[object]]::new()
for ($i = 0; $i -lt (Invoke-Method $iterations 'Count'); $i++) {
    $iteration = Invoke-Method $iterations 'Get' @($i)
    $subsystem = [string](Get-Property $iteration 'Подсистема')
    $table = Get-Property $iteration 'Обработчики'
    # Штатный отбор для пустой ИБ. Только строит дерево, не выполняет обработчики.
    # Режимы сохраняются отдельно: их результаты могут пересекаться.
    foreach ($mode in @('Монопольно', 'Оперативно', 'Отложенно')) {
        $selection = Invoke-Method $module 'ПараметрыОтбораОбработчиков'
        $null = Invoke-Method $selection 'Insert' @('РежимОбновления', $mode)
        $version = [string](Get-Property $iteration 'Версия')
        if ([string]::IsNullOrWhiteSpace($version)) { $version = '0.0.0.0' }
        $tree = Invoke-Method $module 'ОбработчикиОбновленияВИнтервале' @(
            $table, '0.0.0.0', $version, $selection)
        Add-SelectedHandlers (Get-Property $tree 'Rows') $subsystem $mode $selected
    }
    $columns = Get-Property $table 'Columns'
    $names = @()
    for ($c = 0; $c -lt (Invoke-Method $columns 'Count'); $c++) {
        $column = Invoke-Method $columns 'Get' @($c)
        $names += [string](Get-Property $column 'Name')
    }
    $subsystems.Add([ordered]@{name=$subsystem; version=Get-Property $iteration 'Версия';
        registrationModule=Get-Property $iteration 'ИмяОсновногоСерверногоМодуля';
        registeredCount=Invoke-Method $table 'Count'; columns=$names})
    for ($r = 0; $r -lt (Invoke-Method $table 'Count'); $r++) {
        $row = Invoke-Method $table 'Get' @($r)
        $data = [ordered]@{subsystem=$subsystem; ordinal=$r+1}
        foreach ($name in $names) {
            $value = Get-Property $row $name
            if ($null -eq $value -or $value -is [DBNull]) { $data[$name] = $null }
            elseif ([Runtime.InteropServices.Marshal]::IsComObject($value)) {
                # Сложное описание не теряется молча; такие колонки требуют отдельного разбора.
                $data[$name] = [ordered]@{unexpandedCOM=$true}
            } else { $data[$name] = $value }
        }
        $rows.Add($data)
    }
}
$result = [ordered]@{configuration=Get-Property (Get-Property $connection 'Metadata') 'Name';
    version=Get-Property (Get-Property $connection 'Metadata') 'Version';
    subsystemCount=$subsystems.Count; registeredCount=$rows.Count;
    registrationOnly=$true; selectionFromVersion='0.0.0.0';
    selectedHandlers=$selected; subsystems=$subsystems; handlers=$rows}
$fullPath = [IO.Path]::GetFullPath($OutputPath)
[IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($fullPath)) | Out-Null
$result | ConvertTo-Json -Depth 12 | Set-Content -LiteralPath $fullPath -Encoding utf8
Write-Output "Subsystems=$($subsystems.Count); registered=$($rows.Count); output=$fullPath"
