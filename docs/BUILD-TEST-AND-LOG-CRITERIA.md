# Стенд с нуля, сборка, проверки и оценка журналов

Актуализировано 20.10.2026. Инструкция общая для согласованной пары checkout
мигратора и расширения; название ветки не является условием выполнения.
Примеры путей относятся к этому компьютеру и задаются переменными.

## Что прочитать до работы

- [AGENTS.md](../AGENTS.md) — обязательные правила и короткий вход в проект.
- [WRITE-EQUIVALENCE-RULES.md](../WRITE-EQUIVALENCE-RULES.md) — реестр согласованных допущений; главный документ для оценки расхождений.
- [OPEN-MIGRATION-ISSUES.md](../OPEN-MIGRATION-ISSUES.md) — незакрытые вопросы и границы проверенного результата.
- [USER-GUIDE.md](../USER-GUIDE.md) — запуск миграции, продолжение и сверка после исправления.
- [MIGRATION-CHANNEL-COVERAGE.md](../MIGRATION-CHANNEL-COVERAGE.md) — каналы переноса и ограничения покрытия.
- [WRITE-RESUME-JOURNAL-DESIGN.md](../WRITE-RESUME-JOURNAL-DESIGN.md) — устройство write-checkpoints.
- [Ограничения заимствованных регистров](../../buh_migration/docs/BORROWED-REGISTER-STORAGE-LIMITATIONS.md).
- [Покрытие хранилищ](../../buh_migration/docs/DATA-STORAGE-COVERAGE.md).
- [Хозрасчетный и микрорасширение](../../buh_migration/docs/chart-of-accounts-code-length-and-predefined-accounts.md).
- [Ранний служебный запуск](../../buh_migration/docs/NO-INIT-STARTUP-20260923.md).

Сначала смотреть актуальные разделы реестра допущений и реализацию, затем
исторические документы. Дата документа не доказывает, что его исходный дефект
ещё существует. Наличие файла с названием audit также не является правилом допуска.

## 1. Проверить исходники и окружение

```powershell
$MigratorRoot = 'C:\gitlab-repos\1c-migrator-custom'
$ExtensionRoot = 'C:\gitlab-repos\buh_migration'
$A1sRoot = 'C:\gitlab-repos\A1s_package'
$TypicalXml = 'C:\gitlab-repos\1c-bsl-indexer\profiles\buh\dump'
$Platform = 'C:\Program Files\1cv8\8.5.1.1343\bin\1cv8.exe'
$IbCmd = 'C:\Program Files\1cv8\8.5.1.1343\bin\ibcmd.exe'
$Stamp = Get-Date -Format 'yyyyMMdd-HHmmss'
$BuildBase = "C:\1c-dbs\.tmp-package-build-$Stamp"
$NoInitBase = "C:\1c-dbs\.tmp-deferred-init-$Stamp"
$RuntimeBase = "C:\1c-dbs\.tmp-deferred-init-runtime-$Stamp"
$WorkLogs = Join-Path $MigratorRoot "build\stand-$Stamp"
New-Item -ItemType Directory -Path $WorkLogs -Force | Out-Null

# Выполнять для обоих репозиториев; при проверенной ошибке владения использовать
# разовый git -c safe.directory=<этот корень>, не менять глобальный Git config.
git -C $MigratorRoot status --short
git -C $MigratorRoot branch --show-current
git -C $ExtensionRoot status --short
git -C $ExtensionRoot branch --show-current
```

Проверить наличие всех путей и совпадение релизов типовой конфигурации источника
и приёмника. Локальная полная типовая выгрузка имеет релиз 3.0.203.24
(`Configuration.xml/Properties/Version`); не считать это вечным требованием.
Платформа 8.5.1.1343 и ProgID `V85.COMConnector` использовались на текущем стенде.
В скриптах могут остаться старые defaults: платформу, базу, EPF и пользователя
передавать явно. Нужен PowerShell той же разрядности, что и COM-компонента.
Если нужный ProgID не зарегистрирован, сначала определить установленную платформу;
наличие `1cv8.exe` ещё не доказывает доступность COM. Версию EPF сверять через
[assert-migrator-version.ps1](../tools/assert-migrator-version.ps1), не по имени файла.

Не переключать checkout и не сбрасывать незакоммиченные изменения автоматически.
Второй worktree — отдельный набор исходников. Не смешивать EPF/CFE разных сборок.

## 2. Создать настоящую пустую БП, не пустую конфигурацию

`CREATEINFOBASE` создаёт контейнер ИБ, но не загружает БП. Каталог с 1Cv8.1CD
размером около 3 МБ не означает готовый стенд. Удобная проверяемая обёртка:

```powershell
function Invoke-Stand1C {
    param([string]$Step, [string[]]$Arguments)
    $log = Join-Path $WorkLogs ($Step + '.log')
    $result = Join-Path $WorkLogs ($Step + '.result')
    $process = Start-Process -FilePath $Platform -ArgumentList (
        $Arguments + @('/Out', $log, '/DumpResult', $result,
                       '/DisableStartupMessages', '/DisableStartupDialogs')
    ) -WindowStyle Hidden -Wait -PassThru
    if ($process.ExitCode -ne 0 -or !(Test-Path -LiteralPath $result) -or
        (Get-Content -LiteralPath $result -Raw).Trim() -ne '0') {
        throw "Шаг $Step не выполнен; прочитайте $log"
    }
}
if (Test-Path -LiteralPath $BuildBase) { throw 'Требуется новый каталог стенда' }
$createLog = Join-Path $WorkLogs 'create.log'
$created = Start-Process -FilePath $Platform -ArgumentList @(
    'CREATEINFOBASE', ('File="' + $BuildBase + '";'), '/Out', $createLog,
    '/DisableStartupMessages', '/DisableStartupDialogs'
) -WindowStyle Hidden -Wait -PassThru
if ($created.ExitCode -ne 0 -or !(Test-Path -LiteralPath (Join-Path $BuildBase '1Cv8.1CD'))) {
    throw "Создание контейнера не подтверждено; прочитайте $createLog"
}
Invoke-Stand1C 'load-typical' @('DESIGNER', ('/F' + $BuildBase),
    '/LoadConfigFromFiles', $TypicalXml)
Invoke-Stand1C 'update-typical' @('DESIGNER', ('/F' + $BuildBase), '/UpdateDBCfg')
```

В примере пути без пробелов. Для иных путей передавать кавычки в ArgumentList,
учитывая, что Start-Process склеивает массив в командную строку Windows.
Вместо XML можно использовать **чистый типовой CF нужного релиза**:
`DESIGNER /F<новая база> /LoadCfg <типовой.cf>`, затем отдельный `/UpdateDBCfg`.
DT, ранее открывавшаяся база и копия мигрированного приёмника не являются чистой
основой. CFU — пакет обновления, а не полноценная исходная конфигурация.

До следующего шага запрещены ENTERPRISE, COM Connect и тесты, открывающие сеанс.
Сам COM Connect запускает модуль сеанса. Прямые COM-запросы регистров с RLS могут
дополнительно создать пользователя/права БСП; счётчики читать привилегированной EPF.

## 3. Установить и собрать все три расширения до первого сеанса

```powershell
& "$ExtensionRoot\tools\build-extensions.ps1" -InfoBase $BuildBase `
    -Platform $Platform -A1sRoot $A1sRoot
& "$ExtensionRoot\tools\set-project-extension-modes.ps1" `
    -InfoBase $BuildBase -IbCmd $IbCmd `
    -AdminData (Join-Path $WorkLogs 'ibcmd-admin')
```

Первый скрипт последовательно выполняет load/update/dump для:

1. `IT_УвеличениеКодаПланаСчетов` — длина кода Хозрасчетного 10.
2. `IT_ОсновноеРасширение` — бизнес-доработки и служебный запуск миграции.
3. `A1s` — отдельное расширение из собственного проекта.

Ожидать завершения всех шагов и проверять `.result` и `.log`. Между установками
не открывать Предприятие. Второй скрипт использует административный ibcmd:
проверяет активность и отключает SafeMode и защиту от опасных действий без COM.
Простое назначение этих параметров через COM уже после первого входа слишком поздно.

В основном расширении **не включать контроль ДлиныКода Хозрасчетного** и не
пытаться переносить туда изменение длины. Длину 10 обеспечивает микрорасширение.
Актуальное правило — в документе о плане счетов, указанном выше.

Артефакты: `$ExtensionRoot\build\IT_УвеличениеКодаПланаСчетов.cfe`,
`$ExtensionRoot\build\research-deferred-initialization\IT_ОсновноеРасширение.cfe`,
`$A1sRoot\build\A1s.cfe`. Старое слово research в пути — техническое имя каталога,
а не отдельный пользовательский режим. При сборке только мигратора можно брать
три проверенных CFE из последней согласованной поставки; сверить SHA-256.

## 4. Сохранить основу и создать независимые тестовые базы

После закрытия всех Designer/ibcmd-процессов и до первого прикладного сеанса
сохранить копию 1Cv8.1CD со всеми тремя расширениями и настроенными защитами.
Эта основа нужна для каждого независимого сценария:

```powershell
foreach ($testBase in @($NoInitBase, $RuntimeBase)) {
    if (Test-Path -LiteralPath $testBase) { throw "Каталог теста уже существует: $testBase" }
    New-Item -ItemType Directory -Path $testBase | Out-Null
    Copy-Item -LiteralPath (Join-Path $BuildBase '1Cv8.1CD') `
        -Destination (Join-Path $testBase '1Cv8.1CD')
}
```

Не копировать работающую файловую ИБ. Для тестов выбора режима нужны отдельные
копии с именами `.tmp-dual-init-*`; старые no-init fixtures требуют
`.tmp-deferred-init-*`. Проверять guard в самом скрипте и BSL fixture; не убирать
защитный guard, чтобы запустить тест на неподходящей базе. Не использовать один
приёмник после успешной миграции повторно для проверки чистого старта.

## 5. Собрать мигратор и проверочные EPF

```powershell
& "$MigratorRoot\tools\build.ps1" -InfoBase $BuildBase -Platform $Platform `
    -SkipLocalDelivery -SkipRuntimeSmokeTest
$Processor = Join-Path $MigratorRoot 'build\research-deferred-initialization\COMМиграторДанных.epf'
$ProbeXml = Join-Path $ExtensionRoot 'tools\fixtures\no-init-startup-probe\src\NoInitStartupProbe.xml'
$Probe = Join-Path $ExtensionRoot 'build\NoInitStartupProbe.epf'
Invoke-Stand1C 'compile-startup-probe' @('DESIGNER', ('/F' + $BuildBase),
    '/LoadExternalDataProcessorOrReportFromFiles', $ProbeXml, $Probe)
```

SkipRuntimeSmokeTest здесь отделяет компиляцию от выполнения на конкретном
приёмнике. Это **не** успешный runtime-тест. После сборки выполнить следующий
раздел на тестовой копии с расширениями. Другие fixtures собираются тем же
ключом: корневой XML → файл EPF. Если fixture содержит только BSL, читать её
скрипт/комментарии: сначала нужен контейнер внешней обработки, нельзя передать
BSL вместо корневого XML.

## 6. Минимальный набор и полный цикл проверок

```powershell
& "$ExtensionRoot\tools\test-deferred-initialization-empty-base.ps1" `
    -InfoBase $NoInitBase -Report (Join-Path $WorkLogs 'empty-before.json') `
    -IncludeRegisterCounts -InspectionProcessor $Probe
& "$ExtensionRoot\tools\test-separated-a1s.ps1" -InfoBase $RuntimeBase
& "$MigratorRoot\tools\smoke-test.ps1" -InfoBase $RuntimeBase `
    -ExternalProcessor $Processor -COMConnector 'V85.COMConnector' -FullPreflight -UseFullXDTO
& "$MigratorRoot\tools\final-protocol-smoke-test.ps1" `
    -InfoBase $NoInitBase -ExternalProcessor $Processor
& "$ExtensionRoot\tools\test-migrator-form-startup.ps1" `
    -InfoBase $NoInitBase -Platform ($Platform -replace '1cv8.exe$', '1cv8c.exe') `
    -Probe $Probe -Migrator $Processor
& "$ExtensionRoot\tools\test-deferred-initialization-empty-base.ps1" `
    -InfoBase $NoInitBase -Report (Join-Path $WorkLogs 'empty-after.json') `
    -CompareReport (Join-Path $WorkLogs 'empty-before.json') `
    -IncludeRegisterCounts -InspectionProcessor $Probe
```

COM-smoke и проверки A1s выполняются на RuntimeBase; отсутствие побочных
данных от интерактивного старта проверяется отдельно на NoInitBase.
Тест интерактивного запуска создаёт временного администратора с ролями
АдминистраторСистемы, ПолныеПрава и ИнтерактивноеОткрытиеВнешнихОтчетовИОбработок;
ему нужна база без уже созданных платформенных пользователей. Созданного
проверочного пользователя тест удаляет. Проверять результат, а не только выход
клиентского процесса. Если тест завершился исключением, прочитать его finally
и проверить остаточный сеанс/пользователя до следующего теста.

Проверки по изменённой области: `required-phase-stop-smoke-test.ps1`,
`reference-type-checkpoint-smoke-test.ps1`, `predefined-*-smoke-test.ps1`,
`reference-projection-smoke-test.ps1`, `projection-completion-smoke-test.ps1`,
`bsp-normalization-smoke-test.ps1`, `bsp-update-state-smoke-test.ps1`,
`final-settings-readback-smoke-test.ps1`, `platform-users-smoke-test.ps1`,
`repair-journal-*-smoke-test.ps1`, `post-repair-smoke-test.ps1`.
Они имеют разные предпосылки, fixtures и состояния базы: сначала читать param,
guard и тестируемую экспортную функцию. Они не являются одним универсальным
сценарием для последовательного запуска на одном приёмнике.

**Полный перенос** требует двух разных изолированных ИБ: подготовленного
источника с контрольными данными и нового приёмника. Сравнение базы с ней самой
и synthetic smoke-тесты не подтверждают межбазовый перенос. Если реальных данных
нет, явно указать, что проверен синтетический набор, а не пользовательский прогон.
В клиенте приёмника открыть текущую EPF и выполнить «Основную миграцию»; затем
проверить финализацию, закрытие и повторный вход, отчёт, состав данных, контрольные
документы/проводки. Для регрессии продолжения отдельный приёмник остановить
управляемо и продолжить по исходному write-checkpoints в той же папке логов.

Если текущий checkout содержит IT_РежимМиграции и форму выбора, дополнительно
проверять оба режима на отдельных `.tmp-dual-init-*` копиях. Использовать
`test-dual-initialization-choice.ps1`, `test-dual-initialization-form.ps1`,
`test-dual-initialization-pipeline.ps1` в расширении и
`test-dual-initialization-map.ps1` в миграторе, если они присутствуют.
Сначала собрать `tools/fixtures/dual-initialization-probe/src/DualInitializationProbe.xml`.
Явно передать текущую EPF через -Processor: defaults некоторых тестов смотрят
в `build\COMМиграторДанных.epf`. До выбора типовое заполнение запрещено;
после успешной финализации и нового входа форма выбора не должна появляться.
Не применять этот сценарий к checkout без выбора режимов.

Для проверки CFU сделать отдельную копию перенесённого приёмника, установить
подходящее обновление и дождаться **выполнения обработчиков в Предприятии**.
Один успешный UpdateDBCfg не подтверждает успешное прикладное обновление.
Ранее использовавшийся пакет: C:\gitlab-repos\Accounting_3_0_206_19_updsetup;
проверять наличие, допустимые начальные релизы и целевой релиз заново.

## 7. Как оценивать присланные логи

Обычно они находятся в `C:\gitlab-repos\1c-migrator-custom\Journals`.
Пакет может содержать ещё один вложенный каталог с тем же именем: искать рекурсивно.
Не смешивать разные ИБ по похожим timestamp; имена ret/kes/rns — метки конкретных
прогонов, не универсальные роли баз. Хранить обезличивание; суммы Хозрасчетного
не выводить. Допустимы согласованные типы субконто, тип/номер/дата регистратора
и счета без сумм.

Порядок чтения:

1. Заголовок JSONL: migratorVersion, релизы, referenceIdentityPolicy, режим,
   projection/storage policies и фактические флаги. Defaults формы не заменяют
   сохранённые настройки конкретного прогона.
2. `migration-report.html`: рабочее состояние ИБ и статусы всех фаз с допусками.
3. `write-checkpoints*.jsonl`: run_started/resume, object_started/completed,
   phase_completed/aborted, run_completed и последнее исключение. ReferenceShells
   и ObjectData завершены по типам; завершение всей фазы не заменяет эти записи.
   При продолжении старое аварийное завершение остаётся историей, оценивать
   последнюю попытку и последующие контрольные чтения.
4. `00-diagnostic-summary*` и `00-diagnostic-compact*`: число и группировка событий.
   Compact содержит occurrences: не считать строку группы одним исходным событием.
5. Подробный JSONL нужной фазы: ошибка, правило, этап, тип и read-back.
   Summary/compact дублируют сведения подробных файлов: не суммировать их вместе.

| Результат | Критерий |
| --- | --- |
| Перенос подтверждён | Обязательные фазы выполнены, покрытие подтверждено с учётом допусков, нет ошибок вне правил; финализация и версия мигратора подтверждены контрольным чтением. |
| Завершено с допущениями | Каждое отклонение покрыто конкретным действующим правилом и нужным флагом; сохранена диагностика. В отчёте это предупреждения. Пропущенные данные не объявляются скопированными. |
| Рабочий режим включён принудительно | Это подтверждает только возможность рабочего запуска; не подтверждает полноту и эквивалентность переноса. Указать непокрытые ошибки отдельно. |
| Неуспешно / остановлено | Обязательная фаза или предварительный допуск отклонены, реальное несовпадение вне допусков, обрыв/авария либо финализация/версия не подтверждены. |
| Неизвестно | Пакет неполон: нет конца последней попытки, результатов нужных фаз или контрольного чтения. Отсутствие ошибки не заменяет доказательство успеха. |

Сырые `hasErrors=true`, `errorCount>0`, Error-событие или footer `success=false`
сами по себе недостаточны: ошибка может быть исторической либо покрываться
согласованным флагом. Но по наличию флага нельзя автоматически объявить весь тип
или всю фазу успешными — проверить точную область допуска и результат операции.
Неизвестное правило не создавать задним числом.

Примеры обязательного различения:

- Планы обмена и варианты отчётов: при действующем допуске расхождения —
  предупреждения. Обычный документ с отказом ObjectData остаётся блокером.
- Кандидаты в дубли — справочная диагностика, не доказательство дублей или
  неперенесённых объектов. Не смешивать их с ошибкой фактического UUID.
- Формы/история выбора/шкала диаграммы имеют ограниченные правила read-back;
  отсутствие ключа настройки и ошибка её сохранения не равны такому допуску.
- Предварительно незавершённое состояние БСП может нормализоваться при
  финализации по флагу; подтвердить результат. Успешная финализация не означает,
  что обработчики источника реально исполнялись.
- ТипЗначения ПВХ и заполненный порядок счёта должны пройти контроль по текущим
  правилам. Пользовательская предопределённость аналитики не разрешает потерю типов.
- Если остановка до ReferenceShells, нельзя утверждать, что объекты не записались
  из-за ошибки Registers: эта фаза ещё не выполнялась. Лог 19.10.2026 160051
  остановлен на InitialReferenceAdmission: 3621 начальный элемент по 38 типам;
  карта подготовилась, допуск регистров ещё не запускался. Их сопоставление отложено.

Где искать реализацию критериев: `src/COMМиграторДанных/Ext/ObjectModule.bsl`,
функции `ПредставлениеФазыВИтоговомПротоколе`,
`СформироватьИтоговыйПротоколМиграции`, `ТолькоДопущенныеРасхожденияФазы`,
`ПроверитьОбязательнуюФазуПередПродолжением`,
`КонтекстКонтроляПолнотыПередЗавершением`,
`ВыполнитьЗавершениеОтложеннойИнициализации`, а при наличии второго режима —
`ЗавершитьПереносПослеТиповойИнициализации`. Имена искать rg, строки меняются.
Если протокол/код нарушает согласованное правило, фиксировать дефект применения
допуска; нельзя скрывать факт расхождения, снимать флаг ошибки вручную или
считать непрошедшую финализацию успешной.

## 8. Упаковка и окончание работы

Передавать в publisher именно корни собранных проектов. Версия берётся из
ВерсияМигратора(); проверить выпускной RELEASE-<версия>-<режим>.md.
`publish-local-delivery.ps1 -ExtensionRoot ... -A1sRoot ... -PreparationMode ...
-CreateArchive` поддерживает режимы только в тех версиях, где они реализованы;
читать param текущего скрипта. При отсутствии -PreparationMode не добавлять его.
Имя поставки включает суффикс фактической ветки. ZIP: EPF, 3 CFE и основные docs;
не включать checks, audits, refactors и стендовые логи. Проверить содержимое ZIP,
SHA-256 артефактов и совпадение версии загруженной EPF.

Тесты и сборка не означают автоматического согласия на следующий пакет: учитывать
последние указания пользователя. Не удалять временные базы до завершения проверок.
Для очистки выбрать конкретные закрытые каталоги внутри C:\1c-dbs, проверить
абсолютные пути и использовать Remove-Item -LiteralPath в PowerShell. Не удалять
эталон, единственный источник и переданные журналы под видом временных данных.

## История документов

Устаревшие разборы отдельных прогонов, промежуточные аудиты и старые release notes
убраны из текущего дерева. Они доступны через `git log --all -- <путь>` и
`git show <коммит>:<путь>`. Не восстанавливать весь исторический набор для старта
задачи. Сначала найти действующее решение в реестре допущений, ограничениях и коде.
