[CmdletBinding()]
param(
    [string]$InfoBase = 'C:\1c-dbs\.tmp-deferred-init-session-20260923',
    [string]$ExternalProcessor = (Join-Path $PSScriptRoot '..\build\research-deferred-initialization\COMМиграторДанных.epf')
)
$ErrorActionPreference = 'Stop'
if ((Split-Path -Leaf $InfoBase) -notlike '.tmp-deferred-init-*' -and (Split-Path -Leaf $InfoBase) -notlike '.tmp-dual-init-*' -and (Split-Path -Leaf $InfoBase) -notlike '.tmp-delivery-build-*') { throw 'Dedicated test database required.' }
function M($t, $n, [object[]]$a = @()) {
    return ,$t.GetType().InvokeMember($n, [Reflection.BindingFlags]::InvokeMethod, $null, $t, $a)
}
function P($t, $n) { return ,$t.GetType().InvokeMember($n, [Reflection.BindingFlags]::GetProperty, $null, $t, $null) }
function S($t, $n, $v) { $t.GetType().InvokeMember($n, [Reflection.BindingFlags]::SetProperty, $null, $t, @($v)) | Out-Null }
function Assert-Contains($text, $expected) {
    if (-not $text.Contains($expected)) { throw "Missing protocol text: $expected`n$text" }
}
$c = (New-Object -ComObject V85.COMConnector).Connect('File="' + $InfoBase + '";')
$protection = M $c 'NewObject' @('UnsafeOperationProtectionDescription')
S $protection 'UnsafeOperationWarnings' $false
$epf = M (P $c 'ExternalDataProcessors') 'Create' @([IO.Path]::GetFullPath($ExternalProcessor), $false, $protection)
. (Join-Path $PSScriptRoot 'assert-migrator-version.ps1')
Assert-MigratorVersion -Processor $epf
function New-Phase($hasErrors, $coverage, $errors) {
    $journal = M $epf 'СоздатьТаблицуЖурнала'
    return ,(M $c 'NewObject' @('Structure', 'ЕстьОшибки,ПокрытиеФазыПолное,ОшибокЗаписи,ОбъектовОтложено,ОшибкаЗапуска,Журнал',
        $hasErrors, $coverage, $errors, 0, '', $journal))
}
$phases = 'ReferenceShells,Constants,ObjectData,Registers,Recalculations,RegisterTotals,Sequences,ExchangeRegistrations,NumberingState,AdministrativeData,PlatformUsers,SystemStorages,FinalValidation,InitializationFinalization'.Split(',')
$result = M $c 'NewObject' @('Structure', 'ЕстьОшибки,ПокрытиеПолное', $false, $true)
foreach ($phase in $phases) { M $result 'Insert' @($phase, (New-Phase $false $true 0)) | Out-Null }
M (P $result 'InitializationFinalization') 'Insert' @('ИнициализацияРазрешена', $true) | Out-Null
M (P $result 'InitializationFinalization') 'Insert' @('ГотовностьБСППодтверждена', $true) | Out-Null
$success = [string](M $epf 'СформироватьИтоговыйПротоколМиграции' (,$result))
foreach ($phase in $phases) { Assert-Contains $success ($phase + ': hasErrors: false, fullCoverage: true, ErrorsCount=0') }
Assert-Contains $success 'Миграция завершена успешно.'
Assert-Contains $success 'Дедупликация: контроль дублей предопределённых отключён.'
M $epf 'УстановитьКонтрольДублейПредопределенных' @($true) | Out-Null
$unpreparedDedup = [string](M $epf 'СформироватьИтоговыйПротоколМиграции' (,$result))
Assert-Contains $unpreparedDedup 'Дедупликация: карта дублей не подготовлена. Отсутствие дублей не подтверждено.'
M $epf 'УстановитьКонтрольДублейПредопределенных' @($false) | Out-Null
if (-not $success.StartsWith('База переведена в рабочий режим. Состояние БСП завершено: начальное заполнение данных не требуется.')) { throw 'Working mode must be the first line.' }

M $epf 'УстановитьРазрешениеТиповогоЗаполнения' @($true) | Out-Null
$allowed = [string](M $epf 'СформироватьИтоговыйПротоколМиграции' (,$result))
if (-not $allowed.StartsWith('База переведена в рабочий режим. Типовое начальное заполнение разрешено')) { throw 'Allowed initialization misrepresented.' }
M $epf 'УстановитьРазрешениеТиповогоЗаполнения' @($false) | Out-Null

$bad = New-Phase $true $false 2
$journal = P $bad 'Журнал'
1..2 | ForEach-Object {
    $row = M $journal 'Add'
    S $row 'Уровень' 'Ошибка'
    S $row 'ОбъектМетаданных' 'Справочник.ПрочиеДоходыИРасходы'
    S $row 'Сообщение' 'Не удалось записать оболочку.'
    S $row 'Подробности' "техническое исключение=Имя предопределенного занято другим UUID: РезервыПоОплатеТруда`n{ВнешняяОбработка.Модуль(42)}:ВызватьИсключение;"
}
M $result 'Insert' @('ReferenceShells', $bad) | Out-Null
S $result 'ЕстьОшибки' $true
S $result 'ПокрытиеПолное' $false
M $result 'Delete' @('ObjectData') | Out-Null
$final = P $result 'InitializationFinalization'
M $final 'Insert' @('РабочийРежимВключенПринудительно', $true) | Out-Null
$failure = [string](M $epf 'СформироватьИтоговыйПротоколМиграции' (,$result))
Assert-Contains $failure 'ReferenceShells: hasErrors: true, fullCoverage: false, ErrorsCount=2'
Assert-Contains $failure 'РезервыПоОплатеТруда'
Assert-Contains $failure '(повторений: 2)'
Assert-Contains $failure 'ObjectData: hasErrors: false, fullCoverage: false, ErrorsCount=0 [не запускалась]'
Assert-Contains $failure 'Рабочий режим включён принудительно'
if (-not $failure.StartsWith('База переведена в рабочий режим.')) { throw 'Forced working mode missing from header.' }
if ($failure.Contains('Модуль(42)') -or $failure.Contains('Миграция завершена успешно.')) { throw 'Stack or false success leaked into protocol.' }

$stopped = [string](M $epf 'СформироватьИтоговыйПротоколМиграции' @($null, 'Соединение с источником прервано.'))
Assert-Contains $stopped 'Миграция остановлена.'
if (-not $stopped.StartsWith('База не переведена в рабочий режим.')) { throw 'Stopped migration has a false working-mode header.' }
Assert-Contains $stopped 'Причина остановки: Соединение с источником прервано.'
Assert-Contains $stopped 'Краткая причина остановки: Соединение с источником прервано.'
Assert-Contains $stopped 'InitializationFinalization: hasErrors: false, fullCoverage: false, ErrorsCount=0 [не запускалась]'

$failedFinalResult = M $c 'NewObject' @('Structure', 'ЕстьОшибки,ПокрытиеПолное', $true, $false)
M $failedFinalResult 'Insert' @('InitializationFinalization', (New-Phase $true $false 1)) | Out-Null
$failedFinalText = [string](M $epf 'СформироватьИтоговыйПротоколМиграции' (,$failedFinalResult))
Assert-Contains $failedFinalText 'Краткая причина остановки:'
Assert-Contains $failedFinalText 'перевод базы в рабочий режим'

function Add-Event($context, $phase, $level, $metadata, $message, $details = '') {
    $row = M (P $context 'Журнал') 'Add'
    foreach ($pair in @(@('Фаза',$phase), @('Уровень',$level), @('ОбъектМетаданных',$metadata), @('Сообщение',$message), @('Подробности',$details))) {
        S $row $pair[0] $pair[1]
    }
}
$warningResult = M $c 'NewObject' @('Structure', 'ЕстьОшибки,ПокрытиеПолное', $true, $false)
foreach ($phase in $phases) {
    $ctx = New-Phase $false $true 0
    Add-Event $ctx $phase 'Предупреждение' '' 'Применено согласованное допущение.' 'ПравилоЭквивалентности=TEST'
    M $warningResult 'Insert' @($phase, $ctx) | Out-Null
}
$final = P $warningResult 'InitializationFinalization'
M $final 'Insert' @('РабочийРежимВключенПринудительно', $true) | Out-Null
M $final 'Insert' @('СостояниеБСПЗавершеноПринудительно', $true) | Out-Null
$allWarnings = [string](M $epf 'СформироватьИтоговыйПротоколМиграции' (,$warningResult))
foreach ($phase in $phases) { Assert-Contains $allWarnings ($phase + ': hasErrors: false, fullCoverage: true, ErrorsCount=0 [предупреждения]') }
Assert-Contains $allWarnings 'Миграция завершена. Есть предупреждения.'
if ($allWarnings.Contains('Краткая причина остановки:')) { throw 'Accepted warnings were presented as a stop.' }
M $final 'Insert' @('ИсторияБСПСохранена', $true) | Out-Null
M $final 'Insert' @('ПравилоЗавершенияБСП', 'BSP_TARGET_PRESERVE_HISTORY_COMPLETION_V1') | Out-Null
$historyReport = [string](M $epf 'СформироватьИтоговыйПротоколМиграции' (,$warningResult))
Assert-Contains $historyReport 'Предупреждение: история обработчиков сохранена.'
Assert-Contains $historyReport 'Незавершённые обработчики источника признаны завершёнными без выполнения.'
Assert-Contains $historyReport 'BSP_TARGET_PRESERVE_HISTORY_COMPLETION_V1'
if ($historyReport.Contains('BSP_TARGET_FORCED_COMPLETION_V1')) { throw 'History report incorrectly claims legacy clearing.' }
$plans = New-Phase $true $false 3
1..3 | ForEach-Object { Add-Event $plans 'ObjectData' 'Ошибка' 'ПланОбмена.Обмен' 'Расхождение при чтении после записи.' }
M $warningResult 'Insert' @('ObjectData', $plans) | Out-Null
M $epf 'УстановитьПродолжениеПриОшибкахПлановОбмена' @($true) | Out-Null
S $final 'ЕстьОшибки' $true
S $final 'ОшибокЗаписи' 5
S $final 'ПокрытиеФазыПолное' $false
foreach ($phase in @('ObjectData','NumberingState','AdministrativeData','PlatformUsers','FinalValidation')) {
    Add-Event $final 'InitializationFinalization' 'Ошибка' '' 'Завершение инициализации запрещено: перенос данных не подтвержден.' ('Фаза=' + $phase)
}
$users = New-Phase $true $false 1
Add-Event $users 'BSPUpdateState' 'Ошибка' '' 'Проверены условия запуска обновления БСП.' 'Этап=ПослеPlatformUsers.ПриемникПослеЗавершения; НезавершенноеСостояние'
M $warningResult 'Insert' @('PlatformUsers', $users) | Out-Null
$accepted = [string](M $epf 'СформироватьИтоговыйПротоколМиграции' (,$warningResult))
foreach ($phase in @('ObjectData','PlatformUsers','InitializationFinalization')) {
    Assert-Contains $accepted ($phase + ': hasErrors: false, fullCoverage: true, ErrorsCount=0 [предупреждения]')
}
Assert-Contains $accepted 'EXCHANGE_PLANS_MAXIMUM_PROJECTION_V1'
if ($accepted.Contains('завершение запрещено') -or $accepted.Contains('Завершение инициализации запрещено')) { throw 'Superseded finalization rejection leaked.' }
if ((P $final 'ОшибокЗаписи') -ne 5 -or (P $plans 'ОшибокЗаписи') -ne 3) { throw 'Presentation mutated diagnostic counters.' }
M $epf 'УстановитьПродолжениеПриОшибкахПлановОбмена' @($false) | Out-Null
$strict = [string](M $epf 'СформироватьИтоговыйПротоколМиграции' (,$warningResult))
Assert-Contains $strict 'ObjectData: hasErrors: true, fullCoverage: false, ErrorsCount=3'
M $epf 'УстановитьПродолжениеПриОшибкахПлановОбмена' @($true) | Out-Null
Add-Event $plans 'ObjectData' 'Ошибка' 'Документ.РеализацияТоваровУслуг' 'Не удалось записать документ.'
S $plans 'ОшибокЗаписи' 4
Add-Event $final 'InitializationFinalization' 'Ошибка' '' 'Не удалось подготовить рабочий режим.'
S $final 'ОшибокЗаписи' 6
$mixed = [string](M $epf 'СформироватьИтоговыйПротоколМиграции' (,$warningResult))
Assert-Contains $mixed 'ObjectData: hasErrors: true, fullCoverage: false, ErrorsCount=1'
Assert-Contains $mixed 'InitializationFinalization: hasErrors: true, fullCoverage: false, ErrorsCount=1'
Assert-Contains $mixed 'Есть ошибки, не покрытые допущениями'
M $final 'Insert' @('РабочийРежимВключенПринудительно', $false) | Out-Null
M $final 'Insert' @('СостояниеБСПЗавершеноПринудительно', $false) | Out-Null
$unconfirmed = [string](M $epf 'СформироватьИтоговыйПротоколМиграции' (,$warningResult))
Assert-Contains $unconfirmed 'База не переведена в рабочий режим.'
Assert-Contains $unconfirmed 'PlatformUsers: hasErrors: true, fullCoverage: false, ErrorsCount=1'
Assert-Contains $unconfirmed 'InitializationFinalization: hasErrors: true, fullCoverage: false, ErrorsCount=6'
$out = Join-Path $PSScriptRoot '..\build\final-protocol-smoke'

# Duplicate search is advisory in the report, including an incomplete search.
# Real validation errors and the original journal/counters must remain intact.
$duplicates = New-Phase $true $false 1
Add-Event $duplicates 'DuplicateCandidates' 'Ошибка' 'Справочник.Контрагенты' 'Поиск кандидатов в дубли не завершен.' 'Поле=Код'
M $warningResult 'Insert' @('FinalValidation', $duplicates) | Out-Null
$duplicatesReport = [string](M $epf 'СформироватьИтоговыйПротоколМиграции' (,$warningResult))
Assert-Contains $duplicatesReport 'FinalValidation: hasErrors: false, fullCoverage: false, ErrorsCount=0 [предупреждения]'
Assert-Contains $duplicatesReport 'Предупреждение: Кандидаты на дубли — справочная диагностика; поиск выполнен не полностью.'
Assert-Contains $duplicatesReport 'duplicate-candidates-*.jsonl'
if ((P $duplicates 'ОшибокЗаписи') -ne 1 -or -not (P $duplicates 'ЕстьОшибки')) { throw 'Duplicate presentation mutated diagnostics.' }
Add-Event $duplicates 'FinalValidation' 'Ошибка' 'Справочник.Контрагенты' 'Не совпал UUID перенесенного объекта.'
S $duplicates 'ОшибокЗаписи' 2
$duplicatesMixedReport = [string](M $epf 'СформироватьИтоговыйПротоколМиграции' (,$warningResult))
Assert-Contains $duplicatesMixedReport 'FinalValidation: hasErrors: true, fullCoverage: false, ErrorsCount=1'
Assert-Contains $duplicatesMixedReport 'Не совпал UUID перенесенного объекта.'

# A long candidate list remains in the diagnostic file, not in the final message.
$manyCandidates = New-Phase $false $true 0
for ($i=0; $i -lt 1000; $i++) {
    Add-Event $manyCandidates 'DuplicateCandidates' 'Предупреждение' ('Справочник.ТестКандидатов'+$i) 'Совпадение поля у нескольких объектов.' ('Поле=Код; Участники=fixture-'+$i)
}
$candidateOnlyResult = M $c 'NewObject' @('Structure', 'ЕстьОшибки,ПокрытиеПолное', $false, $true)
foreach ($phase in $phases) { M $candidateOnlyResult 'Insert' @($phase, (New-Phase $false $true 0)) | Out-Null }
M (P $candidateOnlyResult 'InitializationFinalization') 'Insert' @('ИнициализацияРазрешена', $true) | Out-Null
M (P $candidateOnlyResult 'InitializationFinalization') 'Insert' @('ГотовностьБСППодтверждена', $true) | Out-Null
M $candidateOnlyResult 'Insert' @('FinalValidation', $manyCandidates) | Out-Null
$manyReport = [string](M $epf 'СформироватьИтоговыйПротоколМиграции' (,$candidateOnlyResult))
Assert-Contains $manyReport 'FinalValidation: hasErrors: false, fullCoverage: true, ErrorsCount=0 [предупреждения]'
Assert-Contains $manyReport 'Миграция завершена. Есть предупреждения.'
if ($manyReport.Contains('Есть ошибки, не покрытые допущениями')) { throw 'Candidates changed migration success status.' }
if ([regex]::Matches($manyReport, 'Кандидаты на дубли — справочная диагностика').Count -ne 1) { throw 'Candidate summary was repeated.' }
if ($manyReport.Contains('ТестКандидатов') -or $manyReport.Contains('fixture-')) { throw 'Candidate details leaked into the final message.' }

New-Item -ItemType Directory -Path $out -Force | Out-Null
$success | Set-Content -LiteralPath (Join-Path $out 'success.txt') -Encoding utf8
$failure | Set-Content -LiteralPath (Join-Path $out 'errors.txt') -Encoding utf8
$stopped | Set-Content -LiteralPath (Join-Path $out 'stopped.txt') -Encoding utf8
$accepted | Set-Content -LiteralPath (Join-Path $out 'warnings.txt') -Encoding utf8
[ordered]@{ passed=$true; phases=$phases.Count; exactStatusAndZeroCounts=$true; groupedCauses=$true; noStacks=$true; unstartedPhases=$true; forcedWorkingMode=$true } | ConvertTo-Json
